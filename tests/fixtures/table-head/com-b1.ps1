# table-head-b1.test.mjs T9: open every b1_*.xlsx written by `node tests/table-head-b1.test.mjs --com <dir>` in real Excel and compare with kitai.json.
# also used by table-head-b2-2.test.mjs --com (b2_*.xlsx: values after a full calculation and column names).
# usage: powershell -NoProfile -File tests/fixtures/table-head/com-b1.ps1 <dir>   (exit 0 = all opened, tables as expected, no repair log, cells as expected)
param([Parameter(Mandatory=$true)][string]$dir)
$list = [IO.File]::ReadAllText((Join-Path $dir 'kitai.json'), [Text.Encoding]::UTF8) | ConvertFrom-Json
if (-not $list.Count) { Write-Output 'no files'; exit 1 }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
$bad = 0; $out = New-Object System.Collections.Generic.List[string]
try {
  foreach ($k in $list) {
    $t0 = Get-Date
    try {
      $b = $x.Workbooks.Open((Join-Path $dir $k.f), 0, $true); $s = $b.Worksheets.Item(1); $n = $s.ListObjects.Count; $ng = ''
      $rep = @(Get-ChildItem $env:TEMP -Filter 'error*.xml' -EA 0 | Where-Object { $_.LastWriteTime -ge $t0 }).Count
      if ($n -ne $k.'表' -or $rep) { $ng += " tables=$n repair=$rep" }
      foreach ($p in $k.'見'.PSObject.Properties) {
        if ($null -eq $p.Value) { continue }
        $v = [string]$s.Range($p.Name).Formula
        if (-not [string]::Equals($v, [string]$p.Value, [StringComparison]::Ordinal)) { $ng += " $($p.Name)=[$($v.Substring(0, [Math]::Min(60, $v.Length)))]" }
      }
      if ($k.'値') {
        $x.CalculateFull()
        foreach ($p in $k.'値'.PSObject.Properties) { $v = [string]$s.Range($p.Name).Value2; if (-not [string]::Equals($v, [string]$p.Value, [StringComparison]::Ordinal)) { $ng += " $($p.Name)=[$v]" } }
      }
      if ($k.'列') {
        $w = @(); for ($i = 1; $i -le $n; $i++) { foreach ($q in $s.ListObjects.Item($i).ListColumns) { $w += [string]$q.Name } }
        if (($w -join '|') -cne (@($k.'列') -join '|')) { $ng += ' columns' }
      }
      $c = @(); for ($i = 1; $i -le $n; $i++) { foreach ($q in $s.ListObjects.Item($i).ListColumns) { $c += "$($q.Name):$($q.TotalsCalculation)" } }
      if ($ng) { $bad++ }
      $out.Add("$($k.f) $($k.'名') " + $(if ($ng) { 'NG' + $ng } else { 'ok' }) + ' ' + ($c -join '|'))
      $b.Close($false)
    } catch { $bad++; $out.Add("$($k.f) $($k.'名') FAIL") }
  }
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$out.Add("files=$($list.Count) bad=$bad")
$out | Write-Output
if ($bad) { exit 1 } else { exit 0 }
