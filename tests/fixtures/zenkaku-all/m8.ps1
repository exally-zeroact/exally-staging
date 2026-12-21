$ErrorActionPreference="Stop"
$x=New-Object -ComObject Excel.Application
$x.Visible=$false; $x.DisplayAlerts=$false
$wb=$x.Workbooks.Add()
$ws=$wb.Worksheets.Item(1)
$ws2=$wb.Worksheets.Add([Type]::Missing,$ws); $ws2.Name="ｶﾅ"; $ws2.Range("A1").Value2=3
$ws.Range("A1").Value2="ABC"; $ws.Range("A2").Value2="ＡＢＣ"
$out=@()
$f=$ws.Range("A1:A5").Find("ＡＢＣ"); $out+=("FIND_default_ABCfull`t"+$(if($f){$f.Address()}else{"none"}))
$f=$ws.Range("A1:A5").Find("ＡＢＣ",[Type]::Missing,[Type]::Missing,1); $out+=("FIND_whole_default`t"+$(if($f){$f.Address()}else{"none"}))
$cases=@('=A1&"＂"','="Ａ＂&"x"','＝＂Ａ"＆"x"','=TEXT(5,"＼０")','＝ＴＥＸＴ（５，＂＼０＂）','=TEXT(5,"０＼円")','=カナ!A1','=ｶﾅ!A1','=TEXT(5,"0＂円＂")')
$i=1
try {
foreach($c in $cases){ $cell=$ws.Range("E"+$i); try{ $cell.Formula2=$c; $out+=($c+"`t"+[string]$cell.Value2+"`t"+$cell.Formula2) } catch { $out+=($c+"`tERR "+$_.Exception.Message) }; $i++ }
} finally { $wb.Close($false); $x.Quit() }
[System.IO.File]::WriteAllLines("$PSScriptRoot\out8.tsv",$out,[System.Text.UTF8Encoding]::new($false))
