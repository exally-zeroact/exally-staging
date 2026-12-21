# table-head.test.mjs T2: open every th_*.xlsx written by `node tests/table-head.test.mjs --com <dir>` in real Excel.
# usage: powershell -NoProfile -File tests/fixtures/table-head/com.ps1 <dir>   (exit 0 = all opened, 1 table each, no repair log)
# a file that does not open is not counted only when moto_NN.xlsx (the same book before any edit) does not open either
param([Parameter(Mandatory=$true)][string]$dir)
$files = @(Get-ChildItem -Path $dir -Filter 'th_*.xlsx' | Sort-Object Name)
if (-not $files.Count) { Write-Output 'no files'; exit 1 }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
$bad = 0; $same = 0; $out = New-Object System.Collections.Generic.List[string]
try {
  foreach ($f in $files) {
    $t0 = Get-Date
    try {
      $b = $x.Workbooks.Open($f.FullName, 0, $true); $s = $b.Worksheets.Item(1); $n = $s.ListObjects.Count
      $rep = @(Get-ChildItem $env:TEMP -Filter 'error*.xml' -EA 0 | Where-Object { $_.LastWriteTime -ge $t0 }).Count
      if ($n -ne 1 -or $rep) { $bad++ }
      $out.Add("$($f.BaseName) OPEN tables=$n repair=$rep A1=[$($s.Range('A1').Formula)] B1=[$($s.Range('B1').Formula)] C1=[$($s.Range('C1').Formula)] A5=[$($s.Range('A5').Formula)] B5=[$($s.Range('B5').Formula)] C5=[$($s.Range('C5').Formula)] E1=[$($s.Range('E1').Formula)]")
      $b.Close($false)
    } catch {
      $m = Join-Path $dir ($f.Name -replace '^th_', 'moto_'); $was = 'none'
      if (Test-Path $m) { try { $b = $x.Workbooks.Open($m, 0, $true); $was = 'opens'; $b.Close($false) } catch { $was = 'fails' } }
      if ($was -ne 'fails') { $bad++ } else { $same++ }
      $out.Add("$($f.BaseName) FAIL before-edit=$was")
    }
  }
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$out.Add("files=$($files.Count) bad=$bad unopenable-before-edit=$same")
$out | Write-Output
if ($bad) { exit 1 } else { exit 0 }
