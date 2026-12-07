param([string]$Sheet='Maker Distribution',[int]$IntervalSeconds=60)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $MyInvocation.MyCommand.Path
$config=Get-Content -LiteralPath (Join-Path $root 'config.json') -Raw|ConvertFrom-Json
$masterPath=Join-Path $root $config.master
$sessionFolder=Join-Path ([IO.Path]::GetTempPath()) ('PCPL_VIEW_'+[guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $sessionFolder -Force)
. (Join-Path $root 'Excel_Helpers.ps1')
function Write-AllocationLog([string]$message){$line=(Get-Date -Format 'HH:mm:ss')+' '+$message;Write-Host $line;Add-Content -LiteralPath (Join-Path $sessionFolder 'Viewer.log') -Value $line -Encoding UTF8}
function Copy-SavedMaster([string]$destination){
 $before=Get-Item -LiteralPath $masterPath
 $signature=$before.LastWriteTimeUtc.Ticks.ToString()+':'+$before.Length
 $modified=$before.LastWriteTime
 $inputStream=New-Object IO.FileStream($masterPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
 try{$outputStream=[IO.File]::Create($destination);try{$inputStream.CopyTo($outputStream)}finally{$outputStream.Dispose()}}finally{$inputStream.Dispose()}
 $after=Get-Item -LiteralPath $masterPath
 $afterSignature=$after.LastWriteTimeUtc.Ticks.ToString()+':'+$after.Length
 if($signature -ne $afterSignature){throw 'Master was saving during the copy; viewer will retry.'}
 return [pscustomobject]@{signature=$signature;modified=$modified}
}
function Resolve-ViewerLink([string]$address){
 if(-not $address){return ''}
 if($address -match '^https?://'){return $address}
 $match=[regex]::Match($address,'(?i)(?:^|[\\/])WhatsApp_Launch[\\/]([A-Za-z0-9_-]+_[a-f0-9]{16}\.html)$')
 if($match.Success){return Join-Path (Join-Path (Split-Path -Parent $masterPath) 'WhatsApp_Launch') $match.Groups[1].Value}
 if([IO.Path]::IsPathRooted($address) -or $address -match '^[A-Za-z][A-Za-z0-9+.-]*:'){return $address}
 return Join-Path (Split-Path -Parent $masterPath) $address
}
function Test-ViewerOpen {
 try{return $display.Workbooks.Count -gt 0}
 catch{if($_.Exception.Message -match '0x800706BA|0x80010108|0x800401FD|disconnected|RPC server') {return $false};return $true}
}
$display=$null;$reader=$null;$view=$null;$source=$null;$snapshot=$null
try{
 if($IntervalSeconds -lt 10){throw 'Viewer interval must be at least 10 seconds.'}
 $initial=Join-Path $sessionFolder 'PCPL_ReadOnly_Master.xlsx';$stamp=Copy-SavedMaster $initial
 $display=New-Object -ComObject Excel.Application;$display.Visible=$true;$display.DisplayAlerts=$false;$display.EnableEvents=$false;$display.AutomationSecurity=3;$display.AskToUpdateLinks=$false
 if([double]$display.Version -lt 14){throw 'Use Windows desktop Excel 2010 or later.'}
 $view=$display.Workbooks.Open([string]$initial,0,$true)
 if(-not $view.ReadOnly){throw 'Viewer did not open read-only.'}
 $view.Worksheets.Item($Sheet).Activate()|Out-Null
 $display.Caption='PCPL Read Only Master Viewer'
 $reader=New-Object -ComObject Excel.Application;$reader.Visible=$false;$reader.DisplayAlerts=$false;$reader.EnableEvents=$false;$reader.AutomationSecurity=3;$reader.AskToUpdateLinks=$false
 $caseSheets=@('All Cases','Maker Distribution','Checker Distribution','Queries and Holds')
 $previous=@{};foreach($name in $caseSheets){$previous[$name]=[int]$view.Worksheets.Item($name).Cells.Item($view.Worksheets.Item($name).Rows.Count,25).End(-4162).Row}
 $lastSignature='';$cycle=0
 Write-AllocationLog ('Viewing saved master: '+$masterPath)
 Write-AllocationLog 'Preparing read-only viewer. Filter Maker Name in column S. Keep this helper open. Close the viewer Excel window to stop.'
 while(Test-ViewerOpen){
  $success=$false
  try{
   $file=Get-Item -LiteralPath $masterPath;$currentSignature=$file.LastWriteTimeUtc.Ticks.ToString()+':'+$file.Length
   if($currentSignature -ne $lastSignature){
    $cycle++;$snapshot=Join-Path $sessionFolder ('Snapshot_'+$cycle+'.xlsx');$stamp=Copy-SavedMaster $snapshot
    $source=$reader.Workbooks.Open([string]$snapshot,0,$true)
    $staged=New-Object 'Collections.Generic.List[object]'
    # Read every sheet before changing the displayed snapshot.
    foreach($name in $caseSheets){
     $s=$source.Worksheets.Item($name);$dest=$view.Worksheets.Item($name)
     $header=Get-RangeValues $s 'A1:AH1';$oldHeader=Get-RangeValues $dest 'A1:AH1'
     for($c=1;$c -le 34;$c++){if([string]$header.GetValue(1,$c) -cne [string]$oldHeader.GetValue(1,$c)){throw 'Master layout changed. Close this viewer and restart it.'}}
     $last=[int]$s.Cells.Item($s.Rows.Count,25).End(-4162).Row
     if($last -gt (1+[int]$config.masterCapacity)){throw 'Master case capacity exceeded. Viewer has not truncated any rows.'}
     $data=$null;if($last -ge 2){$data=Get-RangeValues $s ('A2:AH'+$last)}
     $links=New-Object 'Collections.Generic.List[object]'
     foreach($h in $s.Hyperlinks){
      $anchor=$h.Range;$row=[int]$anchor.Row;$col=[int]$anchor.Column
      if($row -ge 2 -and $row -le $last -and $col -le 34){$links.Add([pscustomobject]@{row=$row;col=$col;address=(Resolve-ViewerLink ([string]$h.Address));sub=[string]$h.SubAddress;tip=[string]$h.ScreenTip;text=[string]$h.TextToDisplay})}
     }
     $staged.Add([pscustomobject]@{name=$name;last=$last;data=$data;links=$links})
    }
    $abstract=Get-RangeValues ($source.Worksheets.Item('Abstract')) ('A2:H'+(@($config.sources).Count+2))
    $sync=Get-RangeValues ($source.Worksheets.Item('Sync Status')) 'A2:E10'
    $source.Close($false);$source=$null
    # No activation or table recreation: the reader's selected tab and filters stay in place.
    $display.ScreenUpdating=$false
    try{
     foreach($payload in $staged){
      $dest=$view.Worksheets.Item($payload.name);$clearTo=[Math]::Max([int]$previous[$payload.name],[int]$payload.last)
      if($clearTo -ge 2){$range=$dest.Range('A2:AH'+$clearTo);$range.ClearContents()|Out-Null;$range.Hyperlinks.Delete()}
      if($payload.last -ge 2){Set-RangeValues $dest ('A2:AH'+$payload.last) $payload.data}
      foreach($h in $payload.links){[void]$dest.Hyperlinks.Add($dest.Cells.Item($h.row,$h.col),$h.address,$h.sub,$h.tip,$h.text)}
      if($dest.ListObjects.Count -gt 0){$dest.ListObjects.Item(1).AutoFilter.ApplyFilter()}
      $previous[$payload.name]=$payload.last
     }
     Set-RangeValues ($view.Worksheets.Item('Abstract')) ('A2:H'+(@($config.sources).Count+2)) $abstract
     Set-RangeValues ($view.Worksheets.Item('Sync Status')) 'A2:E10' $sync
     $view.Saved=$true
    }finally{$display.ScreenUpdating=$true}
    $lastSignature=$stamp.signature
    $count=[Math]::Max(0,[int]$previous['All Cases']-1)
    $display.StatusBar='READ ONLY - saved master '+$stamp.modified.ToString('dd-MM-yyyy HH:mm:ss')+'; viewer refreshed '+(Get-Date -Format 'HH:mm:ss')+'; '+$count+' cases.'
    Write-AllocationLog ('Refreshed '+$count+' saved cases; all 34 columns and folder/WhatsApp hyperlinks copied.')
   }else{$display.StatusBar='READ ONLY - no newer saved master. Last check '+(Get-Date -Format 'HH:mm:ss')+'. Main START_MASTER.cmd must keep running.'}
   $success=$true
  }catch{
   if(-not(Test-ViewerOpen)){break}
   Write-AllocationLog ('Refresh incomplete; retrying: '+$_.Exception.Message)
   try{$display.StatusBar='VIEWER REFRESH INCOMPLETE - see helper; retrying. No changes are written to the shared master.'}catch{}
  }finally{
   if($source){try{$source.Close($false)}catch{};$source=$null}
   if($snapshot -and (Test-Path -LiteralPath $snapshot)){Remove-Item -LiteralPath $snapshot -Force -ErrorAction SilentlyContinue};$snapshot=$null
  }
  $delay=5;if($success){$delay=$IntervalSeconds}
  for($wait=0;$wait -lt $delay;$wait++){Start-Sleep -Seconds 1;if(-not(Test-ViewerOpen)){break}}
 }
}catch{Write-AllocationLog ('VIEWER STOPPED: '+$_.Exception.Message);exit 1}
finally{
 if($source){try{$source.Close($false)}catch{}}
 if($view){try{$view.Close($false)}catch{}}
 if($reader){try{$reader.Quit()}catch{}}
 if($display){try{$display.StatusBar=$false;$display.Quit()}catch{}}
 [GC]::Collect();[GC]::WaitForPendingFinalizers()
 if(Test-Path -LiteralPath $sessionFolder){Remove-Item -LiteralPath $sessionFolder -Recurse -Force -ErrorAction SilentlyContinue}
}
