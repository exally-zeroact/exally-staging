# c0i T1: open each <dir>/*.xlsx read-only in real Excel, read S!E1 -> com.jsonl (one JSON per line)
# usage: powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/c0i/run-com.ps1 <dir> [out=tests/fixtures/c0i/com.jsonl]
# repaired = Excel wrote a new %TEMP%\error*.xml while opening (its repair log)
param($dir, $out)
if (-not $out) { $out = Join-Path $PSScriptRoot 'com.jsonl' }
$tmp = $env:TEMP
function ErrLogs { @(Get-ChildItem -Path $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }) }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false; $x.AskToUpdateLinks = $false
$res = New-Object System.Collections.Generic.List[string]
try {
  foreach ($f in (Get-ChildItem -Path $dir -Filter '*.xlsx' | Sort-Object Name)) {
    $o = [ordered]@{ id = $f.BaseName; opened = $false; repaired = $false; err = $null; formula = $null; formula2 = $null; value = $null }
    $before = ErrLogs
    $wb = $null
    try {
      $wb = $x.Workbooks.Open($f.FullName, 0, $true)
      $o.opened = $true
      $c = $wb.Worksheets.Item(1).Range('E1')
      $o.formula = [string]$c.Formula
      try { $o.formula2 = [string]$c.Formula2 } catch { $o.formula2 = $o.formula }
      $v = $c.Value2
      if ($v -is [int]) { $o.err = 'cell error ' + $v } else { $o.value = $v }
    } catch { $o.err = $_.Exception.Message }
    finally { if ($wb) { $wb.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } }
    $new = @(ErrLogs | Where-Object { $before -notcontains $_ })
    if ($new.Count) { $o.repaired = $true }
    $res.Add(($o | ConvertTo-Json -Compress))
  }
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
[IO.File]::WriteAllLines($out, $res, (New-Object Text.UTF8Encoding $false))
# the day of this record (Excel serial); c0i-mon.test.mjs shifts TODAY/NOW answers by the days passed since
[IO.File]::WriteAllText((Join-Path (Split-Path -Parent ([IO.Path]::GetFullPath($out))) 'com-day.txt'), ([string][int][DateTime]::Today.ToOADate()) + "`n")
Write-Output ("wrote " + $res.Count + " -> " + $out)
