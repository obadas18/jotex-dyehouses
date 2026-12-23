<#
  JO TEX - masabegh sync
  Reads the dyehouse sheets (Delta, LOTOS, aktsadia) from the workbook "tashkeelat masabegh"
  WITHOUT opening Excel (reads the file as a zip, read-only, macros never run), and sends them
  to the Google Apps Script of the private sheet "JO TEX - lohat al-masabegh". The Apps Script
  picks the open permits and rewrites the tabs the brothers' app reads.

  First time (once):
    powershell -ExecutionPolicy Bypass -File masabegh-sync.ps1 -Setup -Workbook "<full path to .xlsm>" -Url "<Apps Script /exec url>"
    -> writes masabegh-sync.config.json next to this script with a new random key and prints the key.
       Paste that key in Code.gs (line SYNC_KEY) and redeploy the Apps Script (new version).

  Every time after recording a permit (or any time):
    powershell -ExecutionPolicy Bypass -File masabegh-sync.ps1

  Works in Windows PowerShell 5.1 and PowerShell 7. Exit code 0 = ok, 1 = failed.
#>
param(
  [switch]$Setup,
  [string]$Workbook,
  [string]$Url,
  [switch]$DryRun,         # read the workbook and print what would be sent, send nothing
  [switch]$IfChanged,      # sync only if the workbook changed since the last good sync,
                           # and only when it is closed in Excel and saved more than SettleSeconds ago
  [int]$SettleSeconds = 30,
  [switch]$AllowOpen       # with -IfChanged: also sync a workbook that is still open in Excel (it is saved, we read a copy)
)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch {}
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath = Join-Path $Here 'masabegh-sync.config.json'
$LogPath = Join-Path $Here 'masabegh-sync.log'
$StatePath = Join-Path $Here 'masabegh-sync.state'
$SheetNames = @('Delta', 'LOTOS', 'aktsadia')
$MaxCol = 20   # columns A..T

function Write-Log([string]$msg) {
  $line = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + '  ' + $msg
  try { [IO.File]::AppendAllText($LogPath, $line + "`r`n", [Text.Encoding]::UTF8) } catch {}
  Write-Output $line
}
function Read-Config {
  if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "No config. Run once with -Setup -Workbook ... -Url ..." }
  $txt = [IO.File]::ReadAllText($ConfigPath, [Text.Encoding]::UTF8)
  return ($txt | ConvertFrom-Json)
}
function Json-Str([string]$s) {
  $sb = New-Object Text.StringBuilder ($s.Length + 2)
  [void]$sb.Append('"')
  foreach ($ch in $s.ToCharArray()) {
    $code = [int]$ch
    if ($ch -eq '"') { [void]$sb.Append('\"') }
    elseif ($ch -eq '\') { [void]$sb.Append('\\') }
    elseif ($code -lt 32) { [void]$sb.Append('\u' + $code.ToString('x4')) }
    else { [void]$sb.Append($ch) }
  }
  [void]$sb.Append('"')
  return $sb.ToString()
}

if ($Setup) {
  if (-not $Workbook -or -not $Url) { throw "Setup needs -Workbook and -Url" }
  if (-not (Test-Path -LiteralPath $Workbook)) { throw "Workbook not found: $Workbook" }
  $bytes = New-Object byte[] 24
  [Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
  $key = ([BitConverter]::ToString($bytes) -replace '-', '').ToLower()
  $cfg = '{' + '"workbook":' + (Json-Str $Workbook) + ',"url":' + (Json-Str $Url) + ',"key":' + (Json-Str $key) + '}'
  [IO.File]::WriteAllText($ConfigPath, $cfg, (New-Object Text.UTF8Encoding($false)))
  Write-Output "Config saved: $ConfigPath"
  Write-Output "SYNC_KEY = $key"
  Write-Output "Put this key in Code.gs (const SYNC_KEY = '...';) and deploy a new version."
  exit 0
}

# ---------- read the workbook (zip + xml) ----------
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Col-Index([string]$ref) {
  $n = 0
  foreach ($ch in $ref.ToCharArray()) {
    $k = [int]$ch
    if ($k -ge 65 -and $k -le 90) { $n = $n * 26 + ($k - 64) } else { break }
  }
  return $n - 1
}
function Load-Xml($zip, [string]$name) {
  $e = $zip.GetEntry($name)
  if ($null -eq $e) { return $null }
  $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
  try { $x = New-Object Xml.XmlDocument; $x.PreserveWhitespace = $true; $x.LoadXml($sr.ReadToEnd()); return ,$x } finally { $sr.Close() }
}
function Node-Text($node) {
  # text of <si>/<is>: all <t> except phonetic runs
  $s = ''
  foreach ($t in $node.GetElementsByTagName('t', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')) {
    if ($t.ParentNode.LocalName -ne 'rPh') { $s += $t.InnerText }
  }
  return $s
}

function Read-Workbook([string]$path) {
  # copy first so a workbook open in Excel or syncing in OneDrive is never touched
  $tmp = Join-Path ([IO.Path]::GetTempPath()) ('masabegh-' + [Guid]::NewGuid().ToString('N') + '.zip')
  $src = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
  try { $dst = [IO.File]::Create($tmp); try { $src.CopyTo($dst) } finally { $dst.Close() } } finally { $src.Close() }
  $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
  try {
    $MainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $RelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $wb = Load-Xml $zip 'xl/workbook.xml'
    $rels = Load-Xml $zip 'xl/_rels/workbook.xml.rels'
    $target = @{}
    foreach ($rel in $rels.DocumentElement.ChildNodes) { if ($rel.LocalName -eq 'Relationship') { $target[$rel.GetAttribute('Id')] = $rel.GetAttribute('Target') } }
    $shared = New-Object Collections.Generic.List[string]
    $sst = Load-Xml $zip 'xl/sharedStrings.xml'
    if ($null -ne $sst) { foreach ($si in $sst.DocumentElement.ChildNodes) { if ($si.LocalName -eq 'si') { $shared.Add((Node-Text $si)) } } }
    $result = [ordered]@{}
    foreach ($sh in $wb.GetElementsByTagName('sheet', $MainNs)) {
      $name = $sh.GetAttribute('name')
      if ($SheetNames -notcontains $name) { continue }
      $t = $target[$sh.GetAttribute('id', $RelNs)]
      if ($null -eq $t) { throw "Sheet '$name' has no file in the workbook" }
      if ($t.StartsWith('/')) { $t = $t.Substring(1) } else { $t = 'xl/' + $t }
      $x = Load-Xml $zip $t
      $rows = New-Object Collections.Generic.List[object]
      foreach ($row in $x.GetElementsByTagName('row', $MainNs)) {
        $rn = [int]$row.GetAttribute('r')
        $vals = New-Object object[] $MaxCol
        $any = $false
        foreach ($c in $row.ChildNodes) {
          if ($c.LocalName -ne 'c') { continue }
          $ci = Col-Index $c.GetAttribute('r')
          if ($ci -lt 0 -or $ci -ge $MaxCol) { continue }
          $type = $c.GetAttribute('t')
          $v = $null
          $vn = $null; $isn = $null
          foreach ($k in $c.ChildNodes) { if ($k.LocalName -eq 'v') { $vn = $k } elseif ($k.LocalName -eq 'is') { $isn = $k } }
          if ($type -eq 's') { if ($null -ne $vn) { $v = $shared[[int]$vn.InnerText] } }
          elseif ($type -eq 'inlineStr') { if ($null -ne $isn) { $v = Node-Text $isn } }
          elseif ($type -eq 'str') { if ($null -ne $vn) { $v = $vn.InnerText } }
          elseif ($type -eq 'e') { $v = $null }
          elseif ($type -eq 'b') { if ($null -ne $vn) { $v = ($vn.InnerText -eq '1') } }
          else { if ($null -ne $vn -and $vn.InnerText -ne '') { $v = [double]::Parse($vn.InnerText, $Inv) } }
          if ($v -is [string] -and $v.Trim() -eq '') { $v = $null }
          if ($null -ne $v) { $vals[$ci] = $v; $any = $true }
        }
        if ($any) { $rows.Add(@($rn, $vals)) }
      }
      $result[$name] = $rows
    }
    return ,$result
  } finally { $zip.Dispose(); Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
}

function Grid-Json($rows) {
  # rows: list of (rowNumber, values[]) -> JSON array of arrays, row 1 = index 0, empty rows kept
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('[')
  $next = 1
  foreach ($item in $rows) {
    $rn = $item[0]; $vals = $item[1]
    while ($next -lt $rn) { if ($next -gt 1) { [void]$sb.Append(',') }; [void]$sb.Append('[]'); $next++ }
    if ($next -gt 1) { [void]$sb.Append(',') }
    $last = -1
    for ($i = 0; $i -lt $vals.Length; $i++) { if ($null -ne $vals[$i]) { $last = $i } }
    [void]$sb.Append('[')
    for ($i = 0; $i -le $last; $i++) {
      if ($i -gt 0) { [void]$sb.Append(',') }
      $v = $vals[$i]
      if ($null -eq $v) { [void]$sb.Append('null') }
      elseif ($v -is [double]) { [void]$sb.Append($v.ToString('R', $Inv)) }
      elseif ($v -is [bool]) { if ($v) { [void]$sb.Append('true') } else { [void]$sb.Append('false') } }
      else { [void]$sb.Append((Json-Str ([string]$v))) }
    }
    [void]$sb.Append(']')
    $next = $rn + 1
  }
  [void]$sb.Append(']')
  return $sb.ToString()
}

try {
  $cfg = Read-Config
  if (-not $cfg.key -or -not $cfg.url -or -not $cfg.workbook) { throw "Config is missing workbook, url or key" }
  if (-not (Test-Path -LiteralPath $cfg.workbook)) { throw ("Workbook not found: " + $cfg.workbook) }
  $fi = Get-Item -LiteralPath $cfg.workbook
  $stamp = $fi.LastWriteTimeUtc.Ticks.ToString($Inv) + ':' + $fi.Length.ToString($Inv)
  if ($IfChanged) {
    $last = ''
    if (Test-Path -LiteralPath $StatePath) { $last = ([IO.File]::ReadAllText($StatePath)).Trim() }
    if ($last -eq $stamp) { exit 0 }                                   # nothing new: silent
    $owner = Join-Path $fi.DirectoryName ('~$' + $fi.Name.Substring([Math]::Min(2, $fi.Name.Length - 1)))
    $owner2 = Join-Path $fi.DirectoryName ('~$' + $fi.Name)
    if (-not $AllowOpen -and ((Test-Path -LiteralPath $owner) -or (Test-Path -LiteralPath $owner2))) { exit 0 }   # open in Excel: wait
    if (((Get-Date).ToUniversalTime() - $fi.LastWriteTimeUtc).TotalSeconds -lt $SettleSeconds) { exit 0 }   # just saved: wait
    if (-not $AllowOpen) {
      try { $fs = [IO.File]::Open($cfg.workbook, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read); $fs.Close() }
      catch { exit 0 }                                                 # someone is writing it: wait
    }
  }
  try { $sheets = Read-Workbook $cfg.workbook }
  catch { if ($IfChanged -and $_.Exception -is [IO.IOException]) { exit 0 } else { throw } }   # locked right now: try again later
  foreach ($n in $SheetNames) { if (-not $sheets.Contains($n)) { throw "Sheet '$n' not found in the workbook" } }
  $parts = @()
  foreach ($n in $SheetNames) { $parts += ((Json-Str $n) + ':' + (Grid-Json $sheets[$n])) }
  $fileName = [IO.Path]::GetFileName($cfg.workbook)
  $body = '{"action":"sync","key":' + (Json-Str $cfg.key) + ',"file":' + (Json-Str $fileName) + ',"sheets":{' + ($parts -join ',') + '}}'
  if ($DryRun) {
    foreach ($n in $SheetNames) { Write-Output ("{0}: {1} rows" -f $n, $sheets[$n].Count) }
    Write-Output ("payload {0} KB (not sent)" -f [math]::Round($body.Length / 1024))
    exit 0
  }
  try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch {}
  $bytes = [Text.Encoding]::UTF8.GetBytes($body)
  $resp = Invoke-WebRequest -Uri $cfg.url -Method Post -Body $bytes -ContentType 'text/plain; charset=utf-8' -UseBasicParsing -TimeoutSec 120
  $ms = New-Object IO.MemoryStream
  $resp.RawContentStream.Position = 0
  $resp.RawContentStream.CopyTo($ms)
  $text = [Text.Encoding]::UTF8.GetString($ms.ToArray())
  $res = $text | ConvertFrom-Json
  if (-not $res.ok) { throw ("Apps Script said: " + $res.error + $(if ($res.error -eq 'key') { ' (SYNC_KEY in Code.gs does not match the config, or the new version is not deployed)' } else { '' })) }
  Write-Log ("OK  open permits: {0}  rows: {1}  [{2}]" -f $res.permits, $res.rows, (($res.list) -join ', '))
  try { [IO.File]::WriteAllText($StatePath, $stamp) } catch {}
  exit 0
} catch {
  Write-Log ("FAILED  " + $_.Exception.Message + "  (line " + $_.InvocationInfo.ScriptLineNumber + ")")
  exit 1
}
