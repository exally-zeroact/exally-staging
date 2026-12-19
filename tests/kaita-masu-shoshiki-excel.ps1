# kaita-masu-shoshiki-excel.ps1 — c0h §5 / §6 を 実Excel（COM）で 確かめる（作る 時に 1回・結果は kaita-masu-shoshiki.test.mjs の 頭に 書く）
# 使い方: $env:SHOSHIKI_DUMP=<道> で node tests/kaita-masu-shoshiki.test.mjs を 走らせてから
#   powershell -File tests/kaita-masu-shoshiki-excel.ps1 <道>
# 見る 物: S5.xlsx（アプリが 作る 字の 全部）が 修復 なしで 開き、A3〜 の NumberFormat が S5.json の 字と 同じ
#          H1.xlsx の A1 .Text 2026/8/1・B1 10%・D1 和暦（ge 等）の まま・F1 黄の 塗りの まま
param([Parameter(Mandatory=$true)][string]$Dir)
$ErrorActionPreference = 'Stop'
$list = Get-Content -Raw -Encoding UTF8 (Join-Path $Dir 'S5.json') | ConvertFrom-Json
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
$bad = 0
try {
  $wb = $x.Workbooks.Open((Join-Path $Dir 'S5.xlsx'))
  $ws = $wb.Worksheets.Item(1)
  for ($i = 0; $i -lt $list.Count; $i++) {
    $c = $ws.Range('A' + ($i + 3))
    $nf = $c.NumberFormat; $nfl = $c.NumberFormatLocal
    $want = $list[$i]; $norm = ($nf -replace '"', '') -replace '^!', ''
    # ★Excel は 日本語の 字を "年" と 包み直し、¥ の 前に ! を 付ける＝見え方は 同じ（引用符と ! を 外して 比べる）★
    if ($nf -ne $want -and $nfl -ne $want -and $norm -ne $want) { $bad++; "NG  [{0}] NumberFormat=[{1}] Local=[{2}] Text=[{3}]" -f $list[$i], $nf, $nfl, $c.Text }
  }
  "S5: OPEN ok  {0} 字 / 違う {1}" -f $list.Count, $bad
  $wb.Close($false)
} catch { $bad++; "S5: OPEN FAIL " + $_.Exception.Message }
try {
  $wb = $x.Workbooks.Open((Join-Path $Dir 'H1.xlsx'))
  $ws = $wb.Worksheets.Item(1)
  $a = $ws.Range('A1').Text; $b = $ws.Range('B1').Text; $d = $ws.Range('D1').Text; $f = $ws.Range('F1').Interior.Color
  "H1: OPEN ok  A1=[{0}] B1=[{1}] C1=[{2}] D1=[{3}] F1塗り={4} G1=[{5}] H1=[{6}] sheets={7}" -f $a, $b, $ws.Range('C1').Text, $d, $f, $ws.Range('G1').Text, $ws.Range('H1').Text, $wb.Worksheets.Count
  if ($a -ne '2026/8/1') { $bad++; 'NG  A1' }
  if ($b -ne '10%') { $bad++; 'NG  B1' }
  if ($ws.Range('D1').NumberFormat -notmatch 'g') { $bad++; 'NG  D1 和暦 ' + $ws.Range('D1').NumberFormat }
  if ($f -ne 65535) { $bad++; 'NG  F1 塗り' }
  $wb.Close($false)
} catch { $bad++; "H1: OPEN FAIL " + $_.Exception.Message }
$x.Quit()
"kaita-masu-shoshiki-excel: bad=$bad"
exit $bad
