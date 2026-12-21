$ErrorActionPreference="Stop"
$x=New-Object -ComObject Excel.Application
$x.Visible=$false; $x.DisplayAlerts=$false
$wb=$x.Workbooks.Add()
$ws=$wb.Worksheets.Item(1)
$ws2=$wb.Worksheets.Add([Type]::Missing,$ws); $ws2.Name="ＳＨ"; $ws2.Range("A1").Value2=7; $ws2.Range("B2").Value2=1
$ws3=$wb.Worksheets.Add([Type]::Missing,$ws2); $ws3.Name="SX"; $ws3.Range("A1").Value2=9
$ws4=$wb.Worksheets.Add([Type]::Missing,$ws3); $ws4.Name="売上 1"; $ws4.Range("A1").Value2=5
$ws.Range("A1").Value2="ＡＢＣ"; $ws.Range("B1").Value2="金額"; $ws.Range("A2").Value2=1; $ws.Range("B2").Value2=2; $ws.Range("A3").Value2=3; $ws.Range("B3").Value2=4
$lo=$ws.ListObjects.Add(1,$ws.Range("A1:B3"),$null,1); $lo.Name="テーブル1"
$wb.Names.Add("ＮＭ","=10") | Out-Null
$wb.Names.Add("nmx","=20") | Out-Null
$cases=@('＝ＳＵＭ（テーブル1[金額]）','＝ＳＵＭ（テーブル１[金額]）','＝ＳＵＭ（テーブル1［金額］）','=SUM(テーブル１[金額])','=SUM(テーブル1［金額］)',
'＝＇ＳＨ＇！Ａ１','＝＇ＳＸ＇！Ａ１','=ＳＸ!A1','=ｓｘ!A1','＝ｓｈ！Ａ１','=SH!A1','=sh!A1','＝ＮＯＮＥ！Ａ１','＝ＳＨ！Ａ１：Ｂ２','＝ＳＵＭ（ＳＨ！Ａ１：Ｂ２）',
'＝＇売上　１＇！Ａ１','＝＇売上 １＇！Ａ１','＝＇売上 1＇！Ａ１',
'＝ＺＺＺ','＝ＳＵＭ（ＮＭ，１）','=NM','=nm','=ＮＭＸ','＝ＮＭ＆"ａ"')
$out=@(); $i=1
try {
foreach($c in $cases){ $cell=$ws.Range("E"+$i); try{ $cell.Value2=$c; $out+=($c+"`t"+[string]$cell.Value2+"`t"+$cell.Formula) } catch { $out+=($c+"`tERR "+$_.Exception.Message) }; $i++ }
} finally { $wb.Close($false); $x.Quit() }
[System.IO.File]::WriteAllLines("$PSScriptRoot\out5.tsv",$out,[System.Text.UTF8Encoding]::new($false))
