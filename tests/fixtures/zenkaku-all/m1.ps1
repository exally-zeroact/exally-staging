$ErrorActionPreference="Stop"
$x=New-Object -ComObject Excel.Application
$x.Visible=$false
$x.DisplayAlerts=$false
$wb=$x.Workbooks.Add()
$ws=$wb.Worksheets.Item(1)
$ws.Range("A1").Value2=5
$out=@()
$cases=@(
'ＡＢＣ商事',
'１２３',
'１，２３４',
'１２．５',
'２０２６／１２／２２',
'１２：３０',
'＝１＋２',
'＝ＳＵＭ（１，２）',
'＝"ＡＢＣ"＆"ｘ"',
'ＡＢＣ　ＤＥＦ',
'－５',
'１０％',
'￥１，０００',
'＄５',
'Ａ－１',
'（１２３）',
'ＴＲＵＥ',
'＝Ａ１＊２',
'１２３ａｂｃ',
'＝ＴＥＸＴ（１２３４，"＃，＃＃０"）',
'＝ＬＥＮ（"ＡＢ　Ｃ"）',
'　１２３',
'１２３　',
'＝',
'＝＝１',
'ｈｔｔｐ：／／ａ．ｂ',
'１Ｅ３',
'＃Ｎ／Ａ',
'＝ＩＦ（Ａ１＞０，"ｙ"，"ｎ"）'
)
$i=2
foreach($c in $cases){ $cell=$ws.Range("B"+$i); $cell.Value2=$c; $v=$cell.Value2; $t=if($v -ne $null){$v.GetType().Name}else{"null"}; $out+= ($c+"`t"+$t+"`t"+[string]$v+"`t"+$cell.Text+"`t"+$cell.Formula+"`t"+$cell.NumberFormat); $i++ }
$wb.Close($false); $x.Quit()
[System.IO.File]::WriteAllLines("$PSScriptRoot\out.tsv",$out,[System.Text.UTF8Encoding]::new($false))