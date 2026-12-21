# c0i-2 T1: open each <dir>/<id>__<addr>.xlsx read-only in real Excel, read first sheet <addr> -> com-ab.jsonl
# files made by: node tests/c0i-hozon.test.mjs --com <dir>   (it also writes <dir>/cells.json = the written <c> text)
# usage: powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/c0i/run-com-ab.ps1 <dir>
param($dir)
$out = Join-Path $PSScriptRoot 'com-ab.jsonl'; $tmp = $env:TEMP
$cells = [IO.File]::ReadAllText((Join-Path $dir 'cells.json'), [Text.Encoding]::UTF8) | ConvertFrom-Json
function ErrLogs { @(Get-ChildItem -Path $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }) }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false; $x.AskToUpdateLinks = $false
$res = New-Object System.Collections.Generic.List[string]
try {
  foreach ($f in (Get-ChildItem -Path $dir -Filter '*.xlsx' | Sort-Object Name)) {
    $p = $f.BaseName -split '__'
    $o = [ordered]@{ id = $p[0]; c = $cells.($p[0]); opened = $false; repaired = $false; err = $null; formula = $null; text = $null; recalc = $null; tables = 0 }
    $before = ErrLogs; $wb = $null
    try {
      $wb = $x.Workbooks.Open($f.FullName, 0, $true); $o.opened = $true
      $s = $wb.Worksheets.Item(1); $c = $s.Range($p[1])
      $o.tables = $s.ListObjects.Count; $o.formula = [string]$c.Formula; $o.text = [string]$c.Text
      $x.CalculateFull(); $o.recalc = [string]$c.Text
    } catch { $o.err = $_.Exception.Message }
    finally { if ($wb) { $wb.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } }
    if (@(ErrLogs | Where-Object { $before -notcontains $_ }).Count) { $o.repaired = $true }
    $res.Add(($o | ConvertTo-Json -Compress))
  }
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
[IO.File]::WriteAllLines($out, $res, (New-Object Text.UTF8Encoding $false))
Write-Output ("wrote " + $res.Count + " -> " + $out)
