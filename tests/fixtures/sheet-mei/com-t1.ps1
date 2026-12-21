param($f)
[Console]::OutputEncoding=[Text.Encoding]::UTF8;$tmp=$env:TEMP
function ErrLogs { @(Get-ChildItem -Path $tmp -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName }) }
$x=New-Object -ComObject Excel.Application;$x.Visible=$false;$x.DisplayAlerts=$false
try{$b=ErrLogs;$o=[ordered]@{opened=$false;repaired=$false;names=@();err=$null};$wb=$null
 try{$wb=$x.Workbooks.Open($f,0,$true);$o.opened=$true;foreach($s in $wb.Worksheets){$o.names+=((([string]$s.Name).ToCharArray()|%{[int]$_}) -join ',')}}catch{$o.err=$_.Exception.Message}
 finally{if($wb){$wb.Close($false)}}
 if(@(ErrLogs|?{$b -notcontains $_}).Count){$o.repaired=$true}
 Write-Output ($o|ConvertTo-Json -Compress)
}finally{$x.Quit()}
