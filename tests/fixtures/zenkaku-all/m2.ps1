$ErrorActionPreference="Stop"
Add-Type -AssemblyName System.Windows.Forms
$x=New-Object -ComObject Excel.Application
$x.Visible=$false
$x.DisplayAlerts=$false
$wb=$x.Workbooks.Add()
$ws=$wb.Worksheets.Item(1)
$out=@()
$i=1
$fmts=@('＃，＃＃０','０．００','ｙｙｙｙ／ｍ／ｄ','ｙｙｙｙ年ｍ月ｄ日','０％','＠','ｈ：ｍｍ','＃，＃＃０"円"','"ＡＢ"０')
foreach($f in $fmts){ $c=$ws.Range("A"+$i); $q=$f.Replace('"','""'); $c.Formula2='=TEXT(46378.5,"'+$q+'")'; $out+=("TEXT`t"+$f+"`t"+[string]$c.Value2+"`t"+$c.Formula); $d=$ws.Range("B"+$i); $d.Value2=1234.5; try{$d.NumberFormatLocal=$f; $out+=("NFL`t"+$f+"`t"+$d.Text+"`t"+$d.NumberFormat)}catch{$out+=("NFL`t"+$f+"`tERR")}; $i++ }
$pastes=@('ＡＢＣ商事','１２３','１，２３４','２０２６／１２／２２','１０％','＝１＋２','ＴＲＵＥ','　１２３','ＡＢＣ　ＤＥＦ','＝"ＡＢ"＆"ｃ"')
$i=1
foreach($p in $pastes){ [System.Windows.Forms.Clipboard]::SetText($p); $ws.Range("D"+$i).Select() | Out-Null; $ws.Paste(); $c=$ws.Range("D"+$i); $v=$c.Value2; $t=if($v -ne $null){$v.GetType().Name}else{"null"}; $out+=("PASTE`t"+$p+"`t"+$t+"`t"+[string]$v+"`t"+$c.Formula); $i++ }
$wb.Close($false); $x.Quit()
[System.IO.File]::WriteAllLines("$PSScriptRoot\out2.tsv",$out,[System.Text.UTF8Encoding]::new($false))