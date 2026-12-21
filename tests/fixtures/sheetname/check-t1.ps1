# SHEETNAME T1 check: open <file> (saved by Exally) in real Excel, write JSON to <out>
# repaired = Excel wrote a new %TEMP%\error*.xml while opening
# usage: powershell -NoProfile -ExecutionPolicy Bypass -File tests/fixtures/sheetname/check-t1.ps1 <file> <out>
param($file, $out)
$tmp = $env:TEMP
function ErrLogs { @(Get-ChildItem -Path $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }) }
$x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false; $x.AskToUpdateLinks = $false
$o = [ordered]@{ opened = $false; repaired = $false; err = $null; sheets = @() }
$before = ErrLogs
$wb = $null
try {
  $wb = $x.Workbooks.Open((Resolve-Path $file).Path, 0, $true)
  $o.opened = $true
  foreach ($s in $wb.Worksheets) {
    $o.sheets += [ordered]@{ name = [string]$s.Name; A1 = $s.Range('A1').Value2; A2 = $s.Range('A2').Value2; B1 = $s.Range('B1').Value2; B1f = [bool]$s.Range('B1').HasFormula; B1formula = [string]$s.Range('B1').Formula; A1color = [double]$s.Range('A1').Interior.Color; row3hidden = [bool]$s.Rows.Item(3).Hidden }
  }
} catch { $o.err = $_.Exception.Message }
finally { if ($wb) { $wb.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }; $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$new = @(ErrLogs | Where-Object { $before -notcontains $_ })
if ($new.Count) { $o.repaired = $true }
[IO.File]::WriteAllText($out, ($o | ConvertTo-Json -Depth 4), (New-Object Text.UTF8Encoding $false))
Write-Output ("wrote " + $out)
