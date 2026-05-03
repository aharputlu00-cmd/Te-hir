import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import base64
from pathlib import Path

st.set_page_config(
    page_title="Henkel Teşhir Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ── Styling ──────────────────────────────────────────────────────────────────
st.markdown("""
<style>
/* Font & base */
html, body, [class*="css"]  { font-family: 'Segoe UI', sans-serif; }

/* Sidebar */
section[data-testid="stSidebar"] { background: #1a1a1a; }
section[data-testid="stSidebar"] * { color: #f0f0f0 !important; }
section[data-testid="stSidebar"] .stMultiSelect span { color: #000 !important; }
section[data-testid="stSidebar"] label { color: #ccc !important; font-size: 12px; }

/* KPI cards */
.kpi-card {
    background: linear-gradient(135deg, #fff 0%, #f8f9fa 100%);
    border-left: 5px solid #E3000F;
    border-radius: 8px;
    padding: 16px 20px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
    text-align: center;
}
.kpi-title { font-size: 12px; color: #666; font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 6px; }
.kpi-value { font-size: 32px; font-weight: 700; color: #1a1a1a; line-height: 1; }
.kpi-sub   { font-size: 11px; color: #999; margin-top: 4px; }

/* Section headers */
.section-header {
    font-size: 14px; font-weight: 700; color: #1a1a1a;
    border-bottom: 2px solid #E3000F;
    padding-bottom: 4px; margin: 20px 0 12px 0;
    text-transform: uppercase; letter-spacing: 0.5px;
}

/* Header bar */
.header-bar {
    background: linear-gradient(90deg, #1a1a1a 0%, #2d2d2d 100%);
    padding: 12px 24px;
    border-radius: 10px;
    margin-bottom: 20px;
    display: flex;
    align-items: center;
    justify-content: space-between;
}

/* Hide streamlit elements */
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
.stDeployButton {display:none;}
</style>
""", unsafe_allow_html=True)

# ── Helpers ───────────────────────────────────────────────────────────────────
def img_to_b64(path: str) -> str:
    try:
        return base64.b64encode(Path(path).read_bytes()).decode()
    except Exception:
        return ""

HENKEL_RED   = "#E3000F"
EKOM_DARK    = "#1a1a1a"
EKOM_MAROON  = "#8B1A1A"
PALETTE      = [HENKEL_RED, "#2d2d2d", "#8B1A1A", "#ff6b6b", "#555", "#888", "#bbb",
                "#c0392b", "#e74c3c", "#922b21", "#641e16", "#cb4335"]

MONTH_TR = {1:"Ocak",2:"Şubat",3:"Mart",4:"Nisan",5:"Mayıs",6:"Haziran",
            7:"Temmuz",8:"Ağustos",9:"Eylül",10:"Ekim",11:"Kasım",12:"Aralık"}

# ── Data loading ──────────────────────────────────────────────────────────────
@st.cache_data(show_spinner="Veri yükleniyor…")
def load_data():
    df = pd.read_excel(
        "teshir_listesi_2026-04-07T23_17_55.744+03_00.xlsx",
        sheet_name="TEŞHİR RAPORU"
    )
    df["ZiyaretTarihi"] = pd.to_datetime(df["ZiyaretTarihiKisa"], utc=True).dt.tz_localize(None)
    df["ZiyaretTarihi"] = df["ZiyaretTarihi"].dt.normalize()

    # Trim whitespace in categorical columns
    for col in ["Bolge","Kanal","Teshir","AktiviteTuru","TeshirdekiUrun","UrunKat3",
                "NeredeKurulu","LokasyonAdi","Sehir","SahaPersoneli","Supervisor","BolgeYoneticisi"]:
        df[col] = df[col].astype(str).str.strip()

    return df

df_raw = load_data()

# ── Header ────────────────────────────────────────────────────────────────────
ekom_b64   = img_to_b64("Firma Logomuz.png")
henkel_b64 = img_to_b64("Henkel-Logo.svg.png")

ekom_img   = f'<img src="data:image/png;base64,{ekom_b64}" height="38">'   if ekom_b64   else "<span style='color:#fff;font-size:22px;font-weight:700'>EKOM</span>"
henkel_img = f'<img src="data:image/png;base64,{henkel_b64}" height="48">' if henkel_b64 else "<span style='color:#E3000F;font-size:22px;font-weight:700'>Henkel</span>"

st.markdown(f"""
<div class="header-bar">
  <div>{ekom_img}</div>
  <div style="color:#fff;font-size:18px;font-weight:700;letter-spacing:1px">HENkel Teşhir Dashboard</div>
  <div>{henkel_img}</div>
</div>
""", unsafe_allow_html=True)

# ── Sidebar Filters ───────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🔍 Filtreler")
    st.markdown("---")

    # Year filter
    years = sorted(df_raw["Yil"].dropna().unique().astype(int).tolist(), reverse=True)
    sel_years = st.multiselect("Yıl", years, default=years)

    # Month filter
    months_all = sorted(df_raw["Ay"].dropna().unique().astype(int).tolist())
    month_labels = {m: MONTH_TR[m] for m in months_all}
    sel_month_labels = st.multiselect("Ay", [MONTH_TR[m] for m in months_all],
                                       default=[MONTH_TR[m] for m in months_all])
    sel_months = [m for m, lbl in month_labels.items() if lbl in sel_month_labels]

    st.markdown("---")

    # Dimension filters
    def make_filter(label, col, df=df_raw):
        opts = sorted(df[col].dropna().unique().tolist())
        return st.multiselect(label, opts, default=opts, key=col)

    sel_bolge   = make_filter("Bölge",            "Bolge")
    sel_kanal   = make_filter("Kanal",             "Kanal")
    sel_sehir   = make_filter("Şehir",             "Sehir")
    sel_bolge_y = make_filter("Bölge Yöneticisi",  "BolgeYoneticisi")
    sel_super   = make_filter("Supervisor",        "Supervisor")
    sel_perso   = make_filter("Saha Personeli",    "SahaPersoneli")

    st.markdown("---")

    sel_teshir  = make_filter("Teşhir Tipi",       "Teshir")
    sel_urun    = make_filter("Ürün",              "TeshirdekiUrun")
    sel_kat3    = make_filter("Ürün Kategorisi",   "UrunKat3")
    sel_akt     = make_filter("Aktivite Türü",     "AktiviteTuru")

# ── Apply Filters ─────────────────────────────────────────────────────────────
mask = (
    df_raw["Yil"].isin(sel_years) &
    df_raw["Ay"].isin(sel_months) &
    df_raw["Bolge"].isin(sel_bolge) &
    df_raw["Kanal"].isin(sel_kanal) &
    df_raw["Sehir"].isin(sel_sehir) &
    df_raw["BolgeYoneticisi"].isin(sel_bolge_y) &
    df_raw["Supervisor"].isin(sel_super) &
    df_raw["SahaPersoneli"].isin(sel_perso) &
    df_raw["Teshir"].isin(sel_teshir) &
    df_raw["TeshirdekiUrun"].isin(sel_urun) &
    df_raw["UrunKat3"].isin(sel_kat3) &
    df_raw["AktiviteTuru"].isin(sel_akt)
)
df = df_raw[mask].copy()

# ── Core Calculations ─────────────────────────────────────────────────────────

# 1. Benzersiz Teşhir — distinct AYLIK UNIQUE values
benzersiz = int(df["AYLIK UNIQUE"].nunique())

# 2. Son Ziyaret Bazlı Teşhir
#    For each location find the most recent visit date within filtered data.
#    Take ALL rows for that location on that max date (no dedup inside same visit).
if not df.empty:
    last_dates = df.groupby("LokasyonAdi")["ZiyaretTarihi"].max().rename("MaxDate")
    df_sv = df.join(last_dates, on="LokasyonAdi")
    df_son_ziyaret = df_sv[df_sv["ZiyaretTarihi"] == df_sv["MaxDate"]].copy()
    son_ziyaret = int(len(df_son_ziyaret))
else:
    df_son_ziyaret = df.copy()
    son_ziyaret = 0

aktif_nokta    = int(df["LokasyonAdi"].nunique())
aktif_personel = int(df["SahaPersoneli"].nunique())
toplam_ziyaret = int(df["PersonelGorevNo"].nunique())

# ── KPI Row ───────────────────────────────────────────────────────────────────
st.markdown('<div class="section-header">Özet Göstergeler</div>', unsafe_allow_html=True)
c1, c2, c3, c4, c5 = st.columns(5)

def kpi(col, title, value, sub=""):
    col.markdown(f"""
    <div class="kpi-card">
        <div class="kpi-title">{title}</div>
        <div class="kpi-value">{value:,}</div>
        <div class="kpi-sub">{sub}</div>
    </div>""", unsafe_allow_html=True)

kpi(c1, "Benzersiz Teşhir",        benzersiz,    "Unique teşhir sayısı")
kpi(c2, "Son Ziyaret Teşhir",      son_ziyaret,  "Son ziyaret bazlı teşhir")
kpi(c3, "Aktif Nokta",             aktif_nokta,  "Ziyaret edilen lokasyon")
kpi(c4, "Saha Personeli",          aktif_personel,"Aktif personel")
kpi(c5, "Toplam Ziyaret (PGN)",    toplam_ziyaret,"Tekil ziyaret sayısı")

st.markdown("<br>", unsafe_allow_html=True)

# ── Chart helpers ──────────────────────────────────────────────────────────────
def bar_h(data: pd.Series, title: str, xlabel: str) -> go.Figure:
    data = data.sort_values(ascending=True).tail(20)
    fig = go.Figure(go.Bar(
        x=data.values, y=data.index,
        orientation="h",
        marker_color=HENKEL_RED,
        text=data.values, textposition="outside"
    ))
    fig.update_layout(
        title=dict(text=title, font=dict(size=13, color="#1a1a1a")),
        xaxis_title=xlabel, yaxis_title="",
        plot_bgcolor="#fff", paper_bgcolor="#fff",
        margin=dict(l=10, r=40, t=40, b=10),
        height=max(300, len(data)*32),
        showlegend=False
    )
    fig.update_xaxes(showgrid=True, gridcolor="#f0f0f0")
    fig.update_yaxes(showgrid=False)
    return fig

def pie_fig(data: pd.Series, title: str) -> go.Figure:
    fig = go.Figure(go.Pie(
        labels=data.index, values=data.values,
        hole=0.42,
        marker=dict(colors=PALETTE),
        textinfo="label+percent",
        textposition="auto"
    ))
    fig.update_layout(
        title=dict(text=title, font=dict(size=13, color="#1a1a1a")),
        plot_bgcolor="#fff", paper_bgcolor="#fff",
        margin=dict(l=10, r=10, t=40, b=10),
        height=350, showlegend=True,
        legend=dict(orientation="v", x=1.02, y=0.5)
    )
    return fig

# ── Tabs: Benzersiz vs Son Ziyaret ───────────────────────────────────────────
tab1, tab2, tab3 = st.tabs(["📊 Benzersiz Teşhir", "🗓️ Son Ziyaret Bazlı", "📋 Detay Tablo"])

# ════════════════════════════════════════════════════════════
# TAB 1 – BENZERSİZ TEŞHİR
# ════════════════════════════════════════════════════════════
with tab1:
    st.markdown('<div class="section-header">Benzersiz Teşhir Analizi</div>', unsafe_allow_html=True)
    st.caption("Aynı teşhir kombinasyonu (lokasyon + teşhir tipi + ürün + …) bir kez sayılır.")

    # For unique: deduplicate on AYLIK UNIQUE
    df_uniq = df.drop_duplicates(subset=["AYLIK UNIQUE"])

    r1c1, r1c2 = st.columns(2)
    with r1c1:
        data = df_uniq["Teshir"].value_counts()
        st.plotly_chart(bar_h(data, "Teşhir Tipi Dağılımı", "Benzersiz Teşhir"), use_container_width=True)
    with r1c2:
        data = df_uniq["TeshirdekiUrun"].value_counts()
        st.plotly_chart(bar_h(data, "Ürün Dağılımı", "Benzersiz Teşhir"), use_container_width=True)

    r2c1, r2c2, r2c3 = st.columns(3)
    with r2c1:
        data = df_uniq["Bolge"].value_counts()
        st.plotly_chart(pie_fig(data, "Bölge Dağılımı"), use_container_width=True)
    with r2c2:
        data = df_uniq["Kanal"].value_counts()
        st.plotly_chart(pie_fig(data, "Kanal Dağılımı"), use_container_width=True)
    with r2c3:
        data = df_uniq["AktiviteTuru"].value_counts()
        st.plotly_chart(pie_fig(data, "Aktivite Türü"), use_container_width=True)

    # Monthly trend
    st.markdown('<div class="section-header">Aylık Trend</div>', unsafe_allow_html=True)
    monthly = df_uniq.groupby(["Yil","Ay"]).size().reset_index(name="Adet")
    monthly["Period"] = monthly.apply(lambda r: f"{MONTH_TR[int(r.Ay)]} {int(r.Yil)}", axis=1)
    monthly = monthly.sort_values(["Yil","Ay"])
    fig_trend = px.bar(monthly, x="Period", y="Adet", color_discrete_sequence=[HENKEL_RED],
                       text="Adet", title="Aylık Benzersiz Teşhir Sayısı")
    fig_trend.update_traces(textposition="outside")
    fig_trend.update_layout(plot_bgcolor="#fff", paper_bgcolor="#fff",
                            xaxis_title="", yaxis_title="Benzersiz Teşhir",
                            margin=dict(t=40, b=10))
    st.plotly_chart(fig_trend, use_container_width=True)

    # Supervisor breakdown
    st.markdown('<div class="section-header">Supervisor Bazlı Dağılım</div>', unsafe_allow_html=True)
    sup_data = df_uniq.groupby("Supervisor").size().reset_index(name="Adet").sort_values("Adet", ascending=False)
    fig_sup = px.bar(sup_data, x="Supervisor", y="Adet", color_discrete_sequence=[HENKEL_RED],
                     text="Adet", title="Supervisor Bazlı Benzersiz Teşhir")
    fig_sup.update_traces(textposition="outside")
    fig_sup.update_layout(plot_bgcolor="#fff", paper_bgcolor="#fff",
                          xaxis_title="", yaxis_title="Benzersiz Teşhir",
                          margin=dict(t=40, b=10), xaxis_tickangle=-30)
    st.plotly_chart(fig_sup, use_container_width=True)

    # Urun x Teshir heatmap
    st.markdown('<div class="section-header">Ürün × Teşhir Tipi Matrisi</div>', unsafe_allow_html=True)
    pivot = df_uniq.pivot_table(index="TeshirdekiUrun", columns="Teshir",
                                 values="AYLIK UNIQUE", aggfunc="count", fill_value=0)
    fig_heat = px.imshow(pivot, color_continuous_scale=["#fff","#ffcccc",HENKEL_RED],
                          aspect="auto", title="Ürün × Teşhir Tipi (Benzersiz Teşhir Sayısı)",
                          text_auto=True)
    fig_heat.update_layout(margin=dict(t=40, b=10))
    st.plotly_chart(fig_heat, use_container_width=True)

# ════════════════════════════════════════════════════════════
# TAB 2 – SON ZİYARET BAZLI
# ════════════════════════════════════════════════════════════
with tab2:
    st.markdown('<div class="section-header">Son Ziyaret Bazlı Teşhir Analizi</div>', unsafe_allow_html=True)
    st.caption("Her lokasyon için seçili dönemdeki en son ziyaret tarihi baz alınır. "
               "Aynı ziyarette aynı teşhir birden fazla girilmişse her biri ayrı sayılır.")

    if df_son_ziyaret.empty:
        st.info("Seçili filtrelerde veri bulunamadı.")
    else:
        r1c1, r1c2 = st.columns(2)
        with r1c1:
            data = df_son_ziyaret["Teshir"].value_counts()
            st.plotly_chart(bar_h(data, "Teşhir Tipi Dağılımı", "Son Ziyaret Teşhir"), use_container_width=True)
        with r1c2:
            data = df_son_ziyaret["TeshirdekiUrun"].value_counts()
            st.plotly_chart(bar_h(data, "Ürün Dağılımı", "Son Ziyaret Teşhir"), use_container_width=True)

        r2c1, r2c2, r2c3 = st.columns(3)
        with r2c1:
            data = df_son_ziyaret["Bolge"].value_counts()
            st.plotly_chart(pie_fig(data, "Bölge Dağılımı"), use_container_width=True)
        with r2c2:
            data = df_son_ziyaret["Kanal"].value_counts()
            st.plotly_chart(pie_fig(data, "Kanal Dağılımı"), use_container_width=True)
        with r2c3:
            data = df_son_ziyaret["AktiviteTuru"].value_counts()
            st.plotly_chart(pie_fig(data, "Aktivite Türü"), use_container_width=True)

        # Son ziyaret tarih dağılımı
        st.markdown('<div class="section-header">Son Ziyaret Tarihlerinin Dağılımı</div>', unsafe_allow_html=True)
        date_dist = df_son_ziyaret.groupby("ZiyaretTarihi").size().reset_index(name="Teşhir Sayısı")
        fig_date = px.bar(date_dist, x="ZiyaretTarihi", y="Teşhir Sayısı",
                          color_discrete_sequence=[HENKEL_RED], text="Teşhir Sayısı",
                          title="Son Ziyaret Tarihlerine Göre Teşhir Sayısı")
        fig_date.update_traces(textposition="outside")
        fig_date.update_layout(plot_bgcolor="#fff", paper_bgcolor="#fff",
                               xaxis_title="Tarih", yaxis_title="Teşhir Sayısı",
                               margin=dict(t=40, b=10))
        st.plotly_chart(fig_date, use_container_width=True)

        # Supervisor breakdown
        st.markdown('<div class="section-header">Supervisor Bazlı Dağılım</div>', unsafe_allow_html=True)
        sup_data = df_son_ziyaret.groupby("Supervisor").size().reset_index(name="Adet").sort_values("Adet", ascending=False)
        fig_sup = px.bar(sup_data, x="Supervisor", y="Adet", color_discrete_sequence=[HENKEL_RED],
                         text="Adet", title="Supervisor Bazlı Son Ziyaret Teşhir Sayısı")
        fig_sup.update_traces(textposition="outside")
        fig_sup.update_layout(plot_bgcolor="#fff", paper_bgcolor="#fff",
                              xaxis_title="", yaxis_title="Teşhir Sayısı",
                              margin=dict(t=40, b=10), xaxis_tickangle=-30)
        st.plotly_chart(fig_sup, use_container_width=True)

        # Urun x Teshir heatmap
        st.markdown('<div class="section-header">Ürün × Teşhir Tipi Matrisi</div>', unsafe_allow_html=True)
        pivot_sv = df_son_ziyaret.pivot_table(index="TeshirdekiUrun", columns="Teshir",
                                               aggfunc="size", fill_value=0)
        fig_heat2 = px.imshow(pivot_sv, color_continuous_scale=["#fff","#ffcccc",HENKEL_RED],
                               aspect="auto", title="Ürün × Teşhir Tipi (Son Ziyaret Teşhir Sayısı)",
                               text_auto=True)
        fig_heat2.update_layout(margin=dict(t=40, b=10))
        st.plotly_chart(fig_heat2, use_container_width=True)

        # Karşılaştırma tablosu: benzersiz vs son ziyaret by channel
        st.markdown('<div class="section-header">Kanal Bazlı Karşılaştırma</div>', unsafe_allow_html=True)
        comp_uniq = df.drop_duplicates(subset=["AYLIK UNIQUE"]).groupby("Kanal").size().rename("Benzersiz Teşhir")
        comp_sv   = df_son_ziyaret.groupby("Kanal").size().rename("Son Ziyaret Teşhir")
        comp = pd.concat([comp_uniq, comp_sv], axis=1).fillna(0).astype(int).reset_index()
        fig_comp = go.Figure()
        fig_comp.add_trace(go.Bar(name="Benzersiz Teşhir",   x=comp["Kanal"], y=comp["Benzersiz Teşhir"],   marker_color=HENKEL_RED))
        fig_comp.add_trace(go.Bar(name="Son Ziyaret Teşhir", x=comp["Kanal"], y=comp["Son Ziyaret Teşhir"], marker_color=EKOM_DARK))
        fig_comp.update_layout(barmode="group", plot_bgcolor="#fff", paper_bgcolor="#fff",
                                xaxis_title="Kanal", yaxis_title="Teşhir Sayısı",
                                title="Kanal Bazlı: Benzersiz vs Son Ziyaret Teşhir",
                                margin=dict(t=40, b=10))
        st.plotly_chart(fig_comp, use_container_width=True)

# ════════════════════════════════════════════════════════════
# TAB 3 – DETAY TABLO
# ════════════════════════════════════════════════════════════
with tab3:
    st.markdown('<div class="section-header">Detay Tablo</div>', unsafe_allow_html=True)

    view_mode = st.radio("Görünüm", ["Benzersiz Teşhir", "Son Ziyaret Bazlı", "Tüm Veri"], horizontal=True)

    if view_mode == "Benzersiz Teşhir":
        df_show = df.drop_duplicates(subset=["AYLIK UNIQUE"])
    elif view_mode == "Son Ziyaret Bazlı":
        df_show = df_son_ziyaret
    else:
        df_show = df

    cols_show = ["ZiyaretTarihi","PersonelGorevNo","Bolge","Kanal","Sehir",
                 "LokasyonAdi","SahaPersoneli","Supervisor","BolgeYoneticisi",
                 "Teshir","AktiviteTuru","TeshirdekiUrun","UrunKat3","NeredeKurulu"]

    st.markdown(f"**{len(df_show):,}** satır gösteriliyor")

    st.dataframe(
        df_show[cols_show].rename(columns={
            "ZiyaretTarihi":"Tarih","PersonelGorevNo":"PGN","Bolge":"Bölge",
            "Sehir":"Şehir","LokasyonAdi":"Lokasyon","SahaPersoneli":"Personel",
            "BolgeYoneticisi":"Bölge Yöneticisi","AktiviteTuru":"Aktivite",
            "TeshirdekiUrun":"Ürün","UrunKat3":"Ürün Kategorisi","NeredeKurulu":"Konum"
        }).reset_index(drop=True),
        use_container_width=True,
        height=500
    )

    # Download button
    @st.cache_data
    def to_excel(df_export):
        return df_export.to_csv(index=False).encode("utf-8-sig")

    st.download_button(
        "⬇️ CSV İndir",
        data=to_excel(df_show[cols_show]),
        file_name=f"henkel_teshir_{view_mode.replace(' ','_')}.csv",
        mime="text/csv"
    )
