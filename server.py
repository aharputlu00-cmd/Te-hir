"""
Henkel Teşhir Dashboard - Flask Backend
"""
from flask import Flask, jsonify, request, send_from_directory, send_file
from flask_cors import CORS
import pandas as pd
import numpy as np
import os
import io
import uuid
import zipfile
import threading
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed

download_jobs = {}  # {job_id: {status, progress, total, data}}

app = Flask(__name__, static_folder=".")
CORS(app)

BASE = os.path.dirname(os.path.abspath(__file__))
EXCEL = os.path.join(BASE, "teshir_listesi_2026-04-07T23_17_55.744+03_00.xlsx")

print("Veri yükleniyor…")
df_raw = pd.read_excel(EXCEL, sheet_name="TEŞHİR RAPORU")
df_raw["ZiyaretTarihi"] = (
    pd.to_datetime(df_raw["ZiyaretTarihiKisa"], utc=True)
    .dt.tz_localize(None)
    .dt.normalize()
)
STR_COLS = ["Bolge","Kanal","Teshir","AktiviteTuru","TeshirdekiUrun","UrunKat3",
            "NeredeKurulu","LokasyonAdi","Sehir","SahaPersoneli","Supervisor","BolgeYoneticisi",
            "TeshirFotoUrl"]
for c in STR_COLS:
    df_raw[c] = df_raw[c].astype(str).str.strip()
df_raw["TeshirFotoUrl"] = df_raw["TeshirFotoUrl"].str.replace("\\", "/", regex=False)
df_raw["Sehir"] = df_raw["Sehir"].replace("İstanbul Avrupa", "İstanbul")

df_rut = pd.read_excel(EXCEL, sheet_name="Güncel Rut Detayı")
df_rut.columns = ["Bolge","Supervisor","Sehir","LokasyonAdi","Musteri","Kanal"]
for c in df_rut.columns:
    df_rut[c] = df_rut[c].astype(str).str.strip()

print(f"Yüklendi. Satır: {len(df_raw):,}  |  Rut: {len(df_rut):,}")


def apply_filters(df: pd.DataFrame, p: dict) -> pd.DataFrame:
    def filt(col, key):
        vals = p.get(key, [])
        if vals:
            df2 = df[df[col].isin(vals)]
            return df2
        return df
    df = filt("Yil",           "yil")
    df = filt("Ay",            "ay")
    df = filt("Bolge",         "bolge")
    df = filt("Kanal",         "kanal")
    df = filt("Sehir",         "sehir")
    df = filt("BolgeYoneticisi","bolge_y")
    df = filt("Supervisor",    "supervisor")
    df = filt("SahaPersoneli", "personel")
    df = filt("Teshir",        "teshir")
    df = filt("TeshirdekiUrun","urun")
    df = filt("UrunKat3",      "kat3")
    df = filt("AktiviteTuru",  "aktivite")
    return df


def son_ziyaret(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    last = df.groupby("LokasyonAdi")["ZiyaretTarihi"].max().rename("_MaxDate")
    df2  = df.join(last, on="LokasyonAdi")
    return df2[df2["ZiyaretTarihi"] == df2["_MaxDate"]].drop(columns=["_MaxDate"])


def safe(v):
    if isinstance(v, (np.integer,)): return int(v)
    if isinstance(v, (np.floating,)): return float(v)
    return v


# ── Filter options ────────────────────────────────────────────────────────────
def uniq(col):
    return sorted([v for v in df_raw[col].dropna().unique().tolist() if str(v).strip()])

@app.route("/api/options")
def options():
    MONTH_TR = {1:"Ocak",2:"Şubat",3:"Mart",4:"Nisan",5:"Mayıs",6:"Haziran",
                7:"Temmuz",8:"Ağustos",9:"Eylül",10:"Ekim",11:"Kasım",12:"Aralık"}
    months_raw = sorted(df_raw["Ay"].dropna().unique().astype(int).tolist())
    return jsonify({
        "yil":        sorted(df_raw["Yil"].dropna().unique().astype(int).tolist(), reverse=True),
        "ay":         [{"v": m, "l": MONTH_TR[m]} for m in months_raw],
        "bolge":      uniq("Bolge"),
        "kanal":      uniq("Kanal"),
        "sehir":      uniq("Sehir"),
        "bolge_y":    uniq("BolgeYoneticisi"),
        "supervisor": uniq("Supervisor"),
        "personel":   uniq("SahaPersoneli"),
        "teshir":     uniq("Teshir"),
        "urun":       uniq("TeshirdekiUrun"),
        "kat3":       uniq("UrunKat3"),
        "aktivite":   uniq("AktiviteTuru"),
    })


# ── Main KPI + chart data ─────────────────────────────────────────────────────
@app.route("/api/data", methods=["POST"])
def data():
    p = request.json or {}
    # parse list params (ints for yil/ay)
    for k in ["yil","ay"]:
        if k in p: p[k] = [int(x) for x in p[k]]

    df = apply_filters(df_raw, p)
    df_uniq = df.drop_duplicates(subset=["AYLIK UNIQUE"])
    df_sv   = son_ziyaret(df)

    # Filter rut data — use partial matching for both sehir and supervisor
    # because names differ between sheets (e.g. "Afyon" vs "Afyonkarahisar", "DENİZ ALAZ" vs "DENİZ ALAZ KARAKAŞ")
    df_r = df_rut.copy()
    if p.get("bolge"):
        df_r = df_r[df_r["Bolge"].isin(p["bolge"])]
    if p.get("kanal"):
        df_r = df_r[df_r["Kanal"].isin(p["kanal"])]
    if p.get("sehir"):
        sel_sehir = p["sehir"]
        def sehir_match(rut_s):
            return any(s.startswith(rut_s) or rut_s.startswith(s) for s in sel_sehir)
        df_r = df_r[df_r["Sehir"].apply(sehir_match)]
    if p.get("supervisor"):
        sel_sup = p["supervisor"]
        def sup_match(rut_sup):
            return any(s.startswith(rut_sup) or rut_sup.startswith(s) for s in sel_sup)
        df_r = df_r[df_r["Supervisor"].apply(sup_match)]

    # KPIs
    benzersiz    = int(df_uniq["AYLIK UNIQUE"].count())
    sv_count     = int(len(df_sv))
    aktif_nokta  = int(df["LokasyonAdi"].nunique())
    toplam_pgn   = int(df["PersonelGorevNo"].nunique())
    rut_nokta    = int(len(df_r))
    coverage     = round(aktif_nokta / rut_nokta * 100, 1) if rut_nokta else 0

    # City data for map
    city_benzersiz = df_uniq.groupby("Sehir").size().to_dict()
    city_sv        = df_sv.groupby("Sehir").size().to_dict()
    city_rut       = df_r.groupby("Sehir").size().to_dict()
    city_nokta_map = df.groupby("Sehir")["LokasyonAdi"].nunique().to_dict()

    all_cities = set(city_benzersiz.keys()) | set(city_rut.keys())
    cities = []
    for c in all_cities:
        cities.append({
            "sehir":     c,
            "benzersiz": int(city_benzersiz.get(c, 0)),
            "sv":        int(city_sv.get(c, 0)),
            "rut":       int(city_rut.get(c, 0)),
            "nokta":     int(city_nokta_map.get(c, 0)),
        })

    # Monthly trend
    monthly_u = df_uniq.groupby(["Yil","Ay"]).size().reset_index(name="n")
    monthly_s = df_sv.groupby(["Yil","Ay"]).size().reset_index(name="n")
    MONTH_TR = {1:"Oca",2:"Şub",3:"Mar",4:"Nis",5:"May",6:"Haz",
                7:"Tem",8:"Ağu",9:"Eyl",10:"Eki",11:"Kas",12:"Ara"}
    def fmt(r): return f"{MONTH_TR[int(r.Ay)]}'{str(int(r.Yil))[2:]}"
    trend = {}
    for _, r in monthly_u.sort_values(["Yil","Ay"]).iterrows():
        k = fmt(r); trend.setdefault(k, {"label":k,"benzersiz":0,"sv":0})["benzersiz"] = int(r.n)
    for _, r in monthly_s.sort_values(["Yil","Ay"]).iterrows():
        k = fmt(r); trend.setdefault(k, {"label":k,"benzersiz":0,"sv":0})["sv"] = int(r.n)
    trend_list = list(trend.values())

    # Teshir breakdown
    def vc(series): return [{"k":k,"v":int(v)} for k,v in series.value_counts().head(15).items()]

    def top_lokasyon(df_src, n=8):
        s = df_src.groupby("LokasyonAdi").size().sort_values(ascending=False).head(n)
        # Son fotoğraf URL'sini her lokasyon için al
        last_foto = df_src.groupby("LokasyonAdi")["TeshirFotoUrl"].last()
        result = []
        for k, v in s.items():
            url = last_foto.get(k, "")
            if not url or url == "nan":
                url = ""
            result.append({"k": k, "v": int(v), "foto": url})
        return result

    return jsonify({
        "kpi": {
            "benzersiz": benzersiz,
            "sv_count":  sv_count,
            "aktif_nokta": aktif_nokta,
            "toplam_pgn": toplam_pgn,
            "rut_nokta": rut_nokta,
            "coverage": coverage,
        },
        "cities": cities,
        "trend": trend_list,
        "teshir_u":  vc(df_uniq["Teshir"]),
        "teshir_sv": vc(df_sv["Teshir"]),
        "urun_u":    vc(df_uniq["TeshirdekiUrun"]),
        "urun_sv":   vc(df_sv["TeshirdekiUrun"]),
        "kanal_u":   vc(df_uniq["Kanal"]),
        "kanal_sv":  vc(df_sv["Kanal"]),
        "bolge_u":   vc(df_uniq["Bolge"]),
        "supervisor_u":  vc(df_uniq["Supervisor"]),
        "supervisor_sv": vc(df_sv["Supervisor"]),
        "lokasyon_u":    top_lokasyon(df_uniq),
        "lokasyon_sv":   top_lokasyon(df_sv),
    })


def load_excel(path):
    global df_raw, df_rut
    d = pd.read_excel(path, sheet_name="TEŞHİR RAPORU")
    d["ZiyaretTarihi"] = (
        pd.to_datetime(d["ZiyaretTarihiKisa"], utc=True)
        .dt.tz_localize(None).dt.normalize()
    )
    for c in STR_COLS:
        d[c] = d[c].astype(str).str.strip()
    d["TeshirFotoUrl"] = d["TeshirFotoUrl"].str.replace("\\", "/", regex=False)
    d["Sehir"] = d["Sehir"].replace("İstanbul Avrupa", "İstanbul")
    df_raw = d

    r = pd.read_excel(path, sheet_name="Güncel Rut Detayı")
    r.columns = ["Bolge","Supervisor","Sehir","LokasyonAdi","Musteri","Kanal"]
    for c in r.columns:
        r[c] = r[c].astype(str).str.strip()
    df_rut = r
    print(f"Yüklendi: {len(df_raw):,} satır | Rut: {len(df_rut):,}")


@app.route("/api/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "Dosya bulunamadı"}), 400
    f = request.files["file"]
    if not f.filename.endswith(".xlsx"):
        return jsonify({"ok": False, "error": "Sadece .xlsx dosyası yüklenebilir"}), 400
    save_path = os.path.join(BASE, f.filename)
    f.save(save_path)
    try:
        load_excel(save_path)
        return jsonify({"ok": True, "rows": len(df_raw), "rut": len(df_rut), "file": f.filename})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


DOWNLOAD_LIMIT = 3000

def fetch_image(url):
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=20) as r:
            return r.read()
    except:
        return None

def build_zip_job(job_id, photos):
    job = download_jobs[job_id]
    buf = io.BytesIO()
    try:
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as zf:
            with ThreadPoolExecutor(max_workers=10) as ex:
                futures = {ex.submit(fetch_image, p["foto"]): p for p in photos}
                for future in as_completed(futures):
                    p = futures[future]
                    data = future.result()
                    job["progress"] += 1
                    if data:
                        ext = p["foto"].rsplit(".", 1)[-1].split("?")[0][:5] or "jpg"
                        safe_lok = p["lokasyon"][:40].replace("/","_").replace("\\","_").replace(":","_")
                        fname = f"{p['tarih']}_{safe_lok}_{job['progress']}.{ext}"
                        zf.writestr(fname, data)
        buf.seek(0)
        job["data"]   = buf.read()
        job["status"] = "done"
    except Exception as e:
        job["status"] = "error"
        job["error"]  = str(e)


@app.route("/api/download-zip", methods=["POST"])
def download_zip_start():
    body = request.json or {}
    photos = body.get("photos", [])  # [{foto, lokasyon, tarih}, ...]

    total = len(photos)
    if total == 0:
        return jsonify({"ok": False, "error": "İndirilecek fotoğraf yok"}), 400
    if total > DOWNLOAD_LIMIT:
        return jsonify({"ok": False, "limit_error": True, "total": total, "limit": DOWNLOAD_LIMIT}), 400

    job_id = uuid.uuid4().hex[:10]
    download_jobs[job_id] = {"status": "running", "progress": 0, "total": total, "data": None, "error": None}
    threading.Thread(target=build_zip_job, args=(job_id, photos), daemon=True).start()
    return jsonify({"ok": True, "job_id": job_id, "total": total})


@app.route("/api/download-progress/<job_id>")
def download_progress(job_id):
    job = download_jobs.get(job_id)
    if not job:
        return jsonify({"ok": False, "error": "Job bulunamadı"}), 404
    return jsonify({"ok": True, "status": job["status"], "progress": job["progress"],
                    "total": job["total"], "error": job.get("error")})


@app.route("/api/download-file/<job_id>")
def download_file(job_id):
    job = download_jobs.get(job_id)
    if not job or job["status"] != "done":
        return jsonify({"ok": False}), 404
    data = job.pop("data")
    download_jobs.pop(job_id, None)
    return send_file(io.BytesIO(data), mimetype="application/zip",
                     as_attachment=True, download_name="henkel_teshir_gorseller.zip")


@app.route("/api/gorseller", methods=["POST"])
def gorseller():
    body = request.json or {}
    mode = body.get("mode", "u")
    p = {k: v for k, v in body.items() if k != "mode"}
    for k in ["yil", "ay"]:
        if k in p: p[k] = [int(x) for x in p[k]]

    df = apply_filters(df_raw, p)
    if mode == "sv":
        df = son_ziyaret(df)
    elif mode == "u":
        df = df.drop_duplicates(subset=["AYLIK UNIQUE"])

    # Yalnızca fotoğrafı olanlar
    df = df[df["TeshirFotoUrl"].notna() & (df["TeshirFotoUrl"] != "") & (df["TeshirFotoUrl"] != "nan")]
    df = df.sort_values("ZiyaretTarihi", ascending=False)

    total = len(df)
    rows = []
    for _, row in df.iterrows():
        rows.append({
            "foto":     str(row["TeshirFotoUrl"]),
            "lokasyon": str(row["LokasyonAdi"]),
            "sehir":    str(row["Sehir"]),
            "tarih":    str(row["ZiyaretTarihi"].date()),
            "personel": str(row["SahaPersoneli"]),
            "teshir":   str(row["Teshir"]),
            "urun":     str(row["TeshirdekiUrun"]),
            "kanal":    str(row["Kanal"]),
        })

    return jsonify({"ok": True, "total": total, "photos": rows})


@app.route("/api/lokasyon", methods=["GET", "POST"])
def lokasyon_detail():
    if request.method == "POST":
        body = request.json or {}
        name = body.get("name", "")
        mode = body.get("mode", "u")
        p = {k: v for k, v in body.items() if k not in ("name", "mode")}
        for k in ["yil", "ay"]:
            if k in p: p[k] = [int(x) for x in p[k]]
    else:
        name = request.args.get("name", "")
        mode = request.args.get("mode", "u")
        p = {}

    # Filtrele
    df = apply_filters(df_raw, p)
    # Son ziyaret moduysa yalnızca son ziyaret satırlarını al
    if mode == "sv":
        df = son_ziyaret(df)
    df = df[df["LokasyonAdi"] == name].copy()
    if df.empty:
        return jsonify({"ok": False, "error": "Lokasyon bulunamadı"}), 404

    df_sorted = df.sort_values("ZiyaretTarihi", ascending=False)

    info = {
        "lokasyon": name,
        "sehir":    df_sorted["Sehir"].iloc[0],
        "bolge":    df_sorted["Bolge"].iloc[0],
        "kanal":    df_sorted["Kanal"].iloc[0],
        "toplam_ziyaret": int(df_sorted["PersonelGorevNo"].nunique()),
        "son_ziyaret": str(df_sorted["ZiyaretTarihi"].iloc[0].date()),
    }

    visits = []
    for _, row in df_sorted.iterrows():
        foto = str(row.get("TeshirFotoUrl", "")).strip()
        if foto == "nan": foto = ""
        visits.append({
            "tarih":    str(row["ZiyaretTarihi"].date()),
            "personel": str(row["SahaPersoneli"]),
            "teshir":   str(row["Teshir"]),
            "urun":     str(row["TeshirdekiUrun"]),
            "aktivite": str(row["AktiviteTuru"]),
            "foto":     foto,
        })

    return jsonify({"ok": True, "info": info, "visits": visits})


@app.route("/")
def index():
    return send_from_directory(BASE, "dashboard.html")

@app.route("/<path:p>")
def static_files(p):
    return send_from_directory(BASE, p)


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument('--port', type=int, default=8502)
    args = parser.parse_args()
    app.run(port=args.port, debug=False)
