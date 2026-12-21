# SHEETNAME T1 material made by real Excel: sheets R&D, O'Brien, a"b, x<y>z, 普通 (A1 = 11,22,33,44,55)
# R&D: A1 fill yellow (RGB 255,255,0) + row 3 hidden + A3=9. Writes tests/fixtures/sheetname/t1.xlsx
# usage: powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/sheetname/mk-t1.ps1
$out = Join-Path $PSScriptRoot 't1.xlsx'
$names = @('R&D', "O'Brien", 'a"b', 'x<y>z', ([string][char]0x666E + [char]0x901A))
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false
try {
  $wb = $x.Workbooks.Add()
  while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  for ($i = 0; $i -lt $names.Count; $i++) { $s = $wb.Worksheets.Item($i + 1); $s.Name = $names[$i]; $s.Range('A1').Value2 = 11 * ($i + 1) }
  $r = $wb.Worksheets.Item(1)
  $r.Range('A1').Interior.Color = 65535
  $r.Range('A3').Value2 = 9
  $r.Rows.Item(3).Hidden = $true
  $r.Activate()
  $wb.RemoveDocumentInformation(99)
  if (Test-Path $out) { Remove-Item $out }
  $wb.SaveAs($out, 51); $wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
Write-Output ("wrote " + $out)
