param($dir)
$tmp=$env:TEMP
function ErrLogs { @(Get-ChildItem -Path $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }) }
$x=New-Object -ComObject Excel.Application;$x.Visible=$false;$x.DisplayAlerts=$false
try{ foreach($f in (Get-ChildItem -Path $dir -Filter '*.xlsx'|Sort-Object Name)){
 $b=ErrLogs;$wb=$null;$o=[ordered]@{id=$f.BaseName;opened=$false;repaired=$false;n=0;last=$null;err=$null}
 try{$wb=$x.Workbooks.Open($f.FullName,0,$true);$o.opened=$true;$o.n=$wb.Worksheets.Count;$nm=[string]$wb.Worksheets.Item($wb.Worksheets.Count).Name;$o.last=(($nm.ToCharArray()|%{[int]$_})-join ',')}catch{$o.err=$_.Exception.Message}
 finally{if($wb){$wb.Close($false)}}
 if(@(ErrLogs|?{$b -notcontains $_}).Count){$o.repaired=$true}
 Write-Output ($o|ConvertTo-Json -Compress)}
}finally{$x.Quit()}
