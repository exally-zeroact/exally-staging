param($inp,$out)
$x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
$res = New-Object System.Collections.Generic.List[string]
try { $wb=$x.Workbooks.Add(); $c=$wb.Worksheets.Item(1).Range("Z1")
 foreach($line in (Get-Content -Encoding UTF8 $inp)){ $p=$line.Split("`t"); $fn=$p[0]; $n=[int]$p[1]
  $num=@(); foreach($i in 0..($n-1)){ $a=@(); foreach($j in 0..($n-1)){ if($j -eq $i){$a+='1'}else{$a+='A1'} }
    try { $c.Formula = "=$fn(" + ($a -join ',') + ")"; $num += $i } catch {} }
  $res.Add("$fn`t$n`t" + ($num -join ',')) }
 $wb.Close($false) } finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$res | Set-Content -Encoding UTF8 $out
