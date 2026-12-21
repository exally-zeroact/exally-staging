$ErrorActionPreference="Stop"
$x=New-Object -ComObject Excel.Application
$x.Visible=$false; $x.DisplayAlerts=$false
$wb=$x.Workbooks.Add()
$ws=$wb.Worksheets.Item(1)
$ws2=$wb.Worksheets.Add([Type]::Missing,$ws); $ws2.Name="SX"; $ws2.Range("A1").Value2=9
$ws.Range("A1").Value2=1; $ws.Range("A2").Value2=2
$wb.Names.Add("ｘ","=100") | Out-Null
$cases=@('＝ＬＥＴ(y,1,y+1)','=LET(y,1,y＋1)','=LET(y,1,y&"ＡＢ")','=LAMBDA(q,q*2)（3）','=ＬＡＭＢＤＡ(q,q*2)(3)')
$out=@(); $i=1
try {
foreach($c in $cases){ $cell=$ws.Range("E"+$i); try{ $cell.Formula2=$c; $out+=($c+"`t"+[string]$cell.Value2+"`t"+$cell.Formula2) } catch { $out+=($c+"`tERR "+$_.Exception.Message) }; $i++ }
} finally { $wb.Close($false); $x.Quit() }
[System.IO.File]::WriteAllLines("$PSScriptRoot\out7.tsv",$out,[System.Text.UTF8Encoding]::new($false))
