# c0i T3 material made by real Excel: Sheet1 A1:A3=1,2,3 B1:B3=4,5,6 C1==SUM(A1:A3) (file formula) D1='x' ; S2!A1=7
# usage: powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/c0i/mk-t3.ps1   (writes tests/fixtures/c0i/t3.xlsx)
$out = Join-Path $PSScriptRoot 't3.xlsx'
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  while ($wb.Worksheets.Count -gt 2) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $s = $wb.Worksheets.Item(1); $s.Name = 'Sheet1'
  1..3 | ForEach-Object { $s.Cells.Item($_, 1).Value2 = $_; $s.Cells.Item($_, 2).Value2 = $_ + 3 }
  $s.Range('C1').Formula = '=SUM(A1:A3)'
  $s.Range('D1').Value2 = 'x'
  $t = $wb.Worksheets.Item(2); $t.Name = 'S2'; $t.Range('A1').Value2 = 7
  $s.Activate()
  $wb.RemoveDocumentInformation(99)   # xlRDIAll: no author / last-modified-by / path in the file (pre-push gate)
  if (Test-Path $out) { Remove-Item $out }
  $wb.SaveAs($out, 51); $wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
Write-Output ("wrote " + $out)
