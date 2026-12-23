' Runs masabegh-sync.ps1 -IfChanged with no window (for Task Scheduler)
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & dir & "\masabegh-sync.ps1"" -IfChanged", 0, False
