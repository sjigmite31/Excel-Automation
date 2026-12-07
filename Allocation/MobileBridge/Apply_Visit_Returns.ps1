# Called by the existing office helper, or by the bridge under its office lock.
. (Join-Path $PSScriptRoot 'Bridge_Common.ps1')
function Invoke-PCPLVisitInbox($Book,$Sheet,[string]$Owner,[string]$AllocationRoot){
 if(-not $Book.Saved){return} # Wait for Ctrl+S; never save a user's unfinished edits.
 $bridge=Join-Path $AllocationRoot 'MobileBridge';$inbox=Join-Path $bridge 'Inbox';if(-not(Test-Path -LiteralPath $inbox)){return}
 $packets=@(Get-ChildItem -LiteralPath $inbox -Filter '*.json'|ForEach-Object {[pscustomobject]@{file=$_;packet=(Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8|ConvertFrom-Json)}}|Sort-Object {[int]$_.packet.revision});if(-not $packets.Count){return}
 $sharedRoot='';$visitRoot='';$settingsPath=Join-Path $bridge 'Bridge_Settings.json';if(Test-Path -LiteralPath $settingsPath){$bridgeSettings=Get-Content -LiteralPath $settingsPath -Raw -Encoding UTF8|ConvertFrom-Json;$sharedRoot=[string]$bridgeSettings.sharedAllocationFolder;$visitRoot=[string]$bridgeSettings.visitFolder}
 $ledgerPath=Join-Path $bridge ('Applied\'+($Owner -replace '[^A-Za-z0-9_-]','_')+'.json');$ledger=Read-PCPLMap $ledgerPath
 $values=$Sheet.Range('A2:AH501').Value2;$index=@{}
 for($r=1;$r -le 500;$r++){$id=([string]$values.GetValue($r,25)).Trim();if($id){if(-not $index.ContainsKey($id)){$index[$id]=@()};$index[$id]+=($r+1)}}
 $changed=$false;$ack=New-Object 'Collections.Generic.List[object]';$backupDone=$false
 foreach($item in $packets){
  $file=$item.file;$p=$item.packet;$key=([string]$p.visitId)+':'+[string]$p.revision
  if(-not $index.ContainsKey([string]$p.caseId)){continue}
  $visitFolder=Get-PCPLVisitPath $p $AllocationRoot $sharedRoot $visitRoot
  $latest=0;foreach($known in $ledger.Keys){if($known.StartsWith(([string]$p.visitId)+':')){$latest=[Math]::Max($latest,[int]($known.Split(':')[-1]))}}
  $relocate=$false;if($ledger.ContainsKey($key)){$relocate=([int]$p.revision -eq $latest -and [string]$ledger[$key].folder -cne $visitFolder)}
  if([int]$p.revision -le $latest -and -not $relocate){$done=Join-Path $bridge ('Processed\'+($Owner -replace '[^A-Za-z0-9_-]','_'));[void][IO.Directory]::CreateDirectory($done);Move-Item -LiteralPath $file.FullName -Destination (Join-Path $done $file.Name) -Force;continue}
  if($index[[string]$p.caseId].Count -ne 1){Write-Warning ('Duplicate Case ID; mobile return retained: '+$p.caseId);continue}
  $row=[int]$index[[string]$p.caseId][0];$phone=Get-PCPLMobile $Sheet.Cells.Item($row,16).Value2
  if(-not $p.engineerMobile -or $phone -cne [string]$p.engineerMobile){Write-Warning ('Engineer differs; review mobile return for '+$p.caseId);continue}
  $date=Get-PCPLIsoDate $p.visitDate;if(-not $date){Write-Warning ('Visit date missing in mobile return: '+$p.caseId);continue}
  if(-not(Test-Path -LiteralPath $visitFolder)){Write-Warning ('Visit folder unavailable: '+$p.caseId);continue}
  if(-not $backupDone){$backupDir=Join-Path $bridge 'WorkbookBackups';[void][IO.Directory]::CreateDirectory($backupDir);Copy-PCPLShared ([string]$Book.FullName) (Join-Path $backupDir (($Owner -replace '[^A-Za-z0-9_-]','_')+'_'+(Get-Date -Format 'yyyyMMdd_HHmmss_fff')+'.xlsx'));$backupDone=$true}
  $status=([string]$Sheet.Cells.Item($row,26).Value2).Trim().ToUpperInvariant()
  if(-not $relocate -and $status -in @('','VISIT PENDING','VISIT FOR TOMORROW','VISIT ISSUE')){$Sheet.Cells.Item($row,26).NumberFormat='@';$Sheet.Cells.Item($row,26).Value2='VISIT DONE';$Sheet.Cells.Item($row,13).Value2=[datetime]::ParseExact($date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture).ToOADate();$Sheet.Cells.Item($row,13).NumberFormat='dd-mm-yyyy'}
  $Sheet.Cells.Item($row,17).NumberFormat='@';$Sheet.Cells.Item($row,17).Value2='Y'
  $oldLink=([string]$Sheet.Cells.Item($row,22).Value2).Trim()
  if(-not $oldLink -or $oldLink -eq [string]$p.folder -or $oldLink -eq $visitFolder -or ($ledger.ContainsKey($key) -and $oldLink -eq [string]$ledger[$key].folder)){$Sheet.Cells.Item($row,22).NumberFormat='@';$Sheet.Cells.Item($row,22).Value2=$visitFolder}
  else{$note='Mobile visit folder: '+$visitFolder;$remarks=[string]$Sheet.Cells.Item($row,33).Value2;if(-not $remarks.Contains($note)){if(($remarks.Length+$note.Length+2) -gt 32700){throw 'Remarks cell is full; mobile return retained'};$Sheet.Cells.Item($row,33).NumberFormat='@';$Sheet.Cells.Item($row,33).Value2=($remarks+"`r`n"+$note).Trim()}}
  $changed=$true;$ack.Add([pscustomobject]@{key=$key;value=@{caseId=[string]$p.caseId;receivedAt=(Get-Date -Format 's');folder=$visitFolder};file=$file.FullName})
 }
 if($changed){$Book.Save();foreach($item in $ack){$ledger[$item.key]=$item.value};Write-PCPLJson $ledgerPath $ledger;$processed=Join-Path $bridge ('Processed\'+($Owner -replace '[^A-Za-z0-9_-]','_'));[void][IO.Directory]::CreateDirectory($processed);foreach($item in $ack){Move-Item -LiteralPath $item.file -Destination (Join-Path $processed ([IO.Path]::GetFileName($item.file))) -Force};Write-Host ('Mobile returns saved for '+$Owner+': '+$ack.Count)}
}
