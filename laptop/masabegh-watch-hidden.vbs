' Starts masabegh-watch.ps1 in the background with no window (Startup folder + scheduled safety net)
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & dir & "\masabegh-watch.ps1""", 0, False
