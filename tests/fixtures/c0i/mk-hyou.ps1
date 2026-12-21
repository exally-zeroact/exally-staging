# c0i-2 table book made by real Excel: Sheet1 A1:C5 = ListObject (header name/kin/memo, 3 rows, totals row with label + SUM, C5 empty) ; E1=1
# usage: powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/c0i/mk-hyou.ps1   (writes tests/fixtures/c0i/hyou.xlsx)
$out = Join-Path $PSScriptRoot 'hyou.xlsx'
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Add()
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $s = $wb.Worksheets.Item(1); $s.Name = 'Sheet1'
  $r = 1
  foreach ($row in @(@('name','kin','memo'), @('a',1,'x'), @('b',2,'y'), @('c',3,'z'))) { $c = 1; foreach ($v in $row) { $s.Cells.Item($r, $c).Formula = [string]$v; $c++ }; $r++ }
  $l = $s.ListObjects.Add(1, $s.Range('A1:C4'), $null, 1); $l.Name = 'T1'; $l.ShowTotals = $true
  $l.ListColumns.Item(2).TotalsCalculation = 1; $l.ListColumns.Item(3).TotalsCalculation = 0
  $s.Range('E1').Value2 = 1
  $wb.RemoveDocumentInformation(99)
  if (Test-Path $out) { Remove-Item $out }
  $wb.SaveAs($out, 51); $wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
Write-Output ("wrote " + $out)
