<#
  JO TEX - install the masabegh watcher (no admin needed)
  1) Startup-folder shortcut that starts masabegh-watch-hidden.vbs at logon
  2) Scheduled task "JOTEX masabegh sync" every 15 minutes as a safety net (replaces any older task of that name)
  3) Starts the watcher now
  Run: powershell -ExecutionPolicy Bypass -File install-watch.ps1
#>
$ErrorActionPreference = 'Stop'
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Vbs = Join-Path $Here 'masabegh-watch-hidden.vbs'
if (-not (Test-Path -LiteralPath $Vbs)) { throw "Missing $Vbs" }
$Wscript = Join-Path $env:WINDIR 'System32\wscript.exe'

# 1) Startup shortcut
$startup = [Environment]::GetFolderPath('Startup')
$lnkPath = Join-Path $startup 'JOTEX masabegh watch.lnk'
$sh = New-Object -ComObject WScript.Shell
$lnk = $sh.CreateShortcut($lnkPath)
$lnk.TargetPath = $Wscript
$lnk.Arguments = '"' + $Vbs + '"'
$lnk.WorkingDirectory = $Here
$lnk.WindowStyle = 7
$lnk.Save()
Write-Output "Startup shortcut: $lnkPath"

# 2) Safety-net task every 15 minutes, current user, only while logged on
$action = New-ScheduledTaskAction -Execute $Wscript -Argument ('"' + $Vbs + '"') -WorkingDirectory $Here
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 15)
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 5) -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName 'JOTEX masabegh sync' -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force | Out-Null
Write-Output "Scheduled task: JOTEX masabegh sync (every 15 min)"

# 3) Start the watcher now (exits at once if it is already running)
Start-Process -FilePath $Wscript -ArgumentList ('"' + $Vbs + '"')
Write-Output "Watcher started. Check masabegh-sync.log for 'WATCH started'."
