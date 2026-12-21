$ErrorActionPreference="Stop"
$x=New-Object -ComObject Excel.Application
$x.Visible=$false; $x.DisplayAlerts=$false
$wb=$x.Workbooks.Add()
$ws=$wb.Worksheets.Item(1)
$ws2=$wb.Worksheets.Add([Type]::Missing,$ws); $ws2.Name="SX"; $ws2.Range("A1").Value2=9
$ws.Range("A1").Value2=1; $ws.Range("A2").Value2=2
$wb.Names.Add("ｘ","=100") | Out-Null
$cases=@('＝ＬＥＴ（数量，５，数量＊２）','=LET(数量,5,数量*2)','＝ＬＥＴ（数量，５，数量＊２＋Ａ１）','=TEXT(5,"0＂円＂")')
$out=@(); $i=1
try {
foreach($c in $cases){ $cell=$ws.Range("E"+$i); try{ $cell.Formula2=$c; $out+=($c+"`t"+[string]$cell.Value2+"`t"+$cell.Formula2) } catch { $out+=($c+"`tERR "+$_.Exception.Message) }; $i++ }
} finally { $wb.Close($false); $x.Quit() }
[System.IO.File]::WriteAllLines("$PSScriptRoot\out9.tsv",$out,[System.Text.UTF8Encoding]::new($false))
