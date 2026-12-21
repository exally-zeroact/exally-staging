param($inp,$out)
$x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
$res = New-Object System.Collections.Generic.List[string]
try { $wb=$x.Workbooks.Add(); $c=$wb.Worksheets.Item(1).Range("Z1")
 foreach($fn in (Get-Content -Encoding UTF8 $inp)){
  $ok=@(); foreach($k in 0,1,2,3,4,5,6,7,30,254,255,256){
   $args1 = (@('1') * $k) -join ','
   try { $c.Formula = "=$fn($args1)"; $ok += $k } catch {} }
  $res.Add("$fn`t" + ($ok -join ',')) }
 $wb.Close($false) } finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
$res | Set-Content -Encoding UTF8 $out
