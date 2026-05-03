Dim objShell, objFSO, klasor
Set objShell = CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")
klasor = objFSO.GetParentFolderName(WScript.ScriptFullName)
objShell.CurrentDirectory = klasor
objShell.Run "python server.py --port 8503", 0, False
