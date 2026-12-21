# rels-order.test.mjs T10: open every ro_*.xlsx written by `node tests/rels-order.test.mjs --com <dir>` in real Excel and compare with kitai.json.
# usage: powershell -NoProfile -File tests/fixtures/rels-order/com.ps1 <dir>   (exit 0 = all opened, no repair log, all values as expected)
param([Parameter(Mandatory=$true)][string]$dir)
$k = Get-Content (Join-Path $dir 'kitai.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false; $bad = 0; $n = 0
try {
  foreach ($p in $k.PSObject.Properties) {
    $n++; $t0 = Get-Date; $ng = @()
    try {
      $b = $x.Workbooks.Open((Join-Path $dir "ro_$($p.Name).xlsx"), 0, $true); $x.CalculateFull()
      if (@(Get-ChildItem $env:TEMP -Filter 'error*.xml' -EA 0 | Where-Object { $_.LastWriteTime -ge $t0 }).Count) { $ng += 'repair' }
      foreach ($q in $p.Value.PSObject.Properties) {
        if ($q.Name -eq 'tables') { $got = $b.Worksheets.Item(1).ListObjects.Count }
        else { $w = $q.Name.Split('!'); $f = $w[1].EndsWith('f'); $c = $b.Worksheets.Item($w[0]).Range($w[1].TrimEnd('f')); $got = if ($f) { $c.Formula } else { $c.Text } }
        if ("$got" -ne "$($q.Value)") { $ng += "$($q.Name)=[$got] want [$($q.Value)]" }
      }
      $b.Close($false)
    } catch { $ng += 'FAIL' }
    if ($ng.Count) { $bad++ }; Write-Output "$($p.Name) $(if ($ng.Count) { $ng -join ' ' } else { 'ok' })"
  }
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
Write-Output "files=$n bad=$bad"; if ($bad -or -not $n) { exit 1 } else { exit 0 }
