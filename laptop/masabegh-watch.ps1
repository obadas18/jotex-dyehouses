<#
  JO TEX - masabegh watcher
  Runs in the background (hidden) while the user is logged in. Every few seconds it looks at the
  workbook's save time and size (no reading, no Excel). When the workbook was saved (open or
  closed in Excel) more than 5 seconds ago and changed since the last good sync, it runs
  masabegh-sync.ps1 -IfChanged -AllowOpen, which reads a copy of the saved file. Only one copy runs at a time; a second start exits at once.
  Start: masabegh-watch-hidden.vbs (Startup folder, and a scheduled task every 15 min as a safety net).
#>
param(
  [int]$PollSeconds = 3,
  [int]$SettleSeconds = 5,
  [int]$RetrySeconds = 20,
  [int]$StopAfter = 0          # test only: stop after N seconds
)
$ErrorActionPreference = 'Stop'
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Sync = Join-Path $Here 'masabegh-sync.ps1'
$ConfigPath = Join-Path $Here 'masabegh-sync.config.json'
$StatePath = Join-Path $Here 'masabegh-sync.state'
$LogPath = Join-Path $Here 'masabegh-sync.log'
$Exe = (Get-Process -Id $PID).Path

function Write-Log([string]$msg) {
  $line = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + '  ' + $msg
  try { [IO.File]::AppendAllText($LogPath, $line + "`r`n", [Text.Encoding]::UTF8) } catch {}
}

$created = $false
$mutex = New-Object Threading.Mutex($true, 'JOTEX-masabegh-watch', [ref]$created)
if (-not $created) { exit 0 }      # already running
try {
  $cfg = ([IO.File]::ReadAllText($ConfigPath, [Text.Encoding]::UTF8)) | ConvertFrom-Json
  $wb = [string]$cfg.workbook
  Write-Log "WATCH started (every $PollSeconds s)"
  $start = Get-Date
  $lastTry = ''
  $lastTryAt = [DateTime]::MinValue
  while ($true) {
    if ($StopAfter -gt 0 -and ((Get-Date) - $start).TotalSeconds -ge $StopAfter) { break }
    Start-Sleep -Seconds $PollSeconds
    try {
      if (-not (Test-Path -LiteralPath $wb)) { continue }
      $fi = Get-Item -LiteralPath $wb
      $stamp = $fi.LastWriteTimeUtc.Ticks.ToString($Inv) + ':' + $fi.Length.ToString($Inv)
      $done = ''
      if (Test-Path -LiteralPath $StatePath) { $done = ([IO.File]::ReadAllText($StatePath)).Trim() }
      if ($done -eq $stamp) { continue }                                         # already synced
      if (((Get-Date).ToUniversalTime() - $fi.LastWriteTimeUtc).TotalSeconds -lt $SettleSeconds) { continue }
      if ($lastTry -eq $stamp -and ((Get-Date) - $lastTryAt).TotalSeconds -lt $RetrySeconds) { continue }   # failed just now: wait
      $lastTry = $stamp; $lastTryAt = Get-Date
      & $Exe -NoProfile -ExecutionPolicy Bypass -File $Sync -IfChanged -AllowOpen -SettleSeconds $SettleSeconds | Out-Null
    } catch {
      Write-Log ("WATCH error: " + $_.Exception.Message)
    }
  }
} finally {
  try { $mutex.ReleaseMutex() } catch {}
  $mutex.Dispose()
}
