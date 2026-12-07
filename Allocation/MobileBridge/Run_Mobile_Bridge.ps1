param([switch]$Once,[switch]$ValidateOnly,[switch]$TestConnection)
$ErrorActionPreference='Stop'
[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
$bridgeRoot=$PSScriptRoot
. (Join-Path $bridgeRoot 'Bridge_Common.ps1')
. (Join-Path $bridgeRoot 'Apply_Visit_Returns.ps1')
$settings=Get-Content -LiteralPath (Join-Path $bridgeRoot 'Bridge_Settings.json') -Raw -Encoding UTF8|ConvertFrom-Json
$allocation=[string]$settings.allocationFolder
$ac=Get-Content -LiteralPath (Join-Path $allocation 'config.json') -Raw -Encoding UTF8|ConvertFrom-Json
$origin='https://pcpl-engineer-visits.pcpl-0903.chatgpt.site'
$headers=@{Origin=$origin;Accept='application/json'};$webSession=$null;$password=$null
$statePath=Join-Path $bridgeRoot 'Bridge_State.json';$state=Read-PCPLMap $statePath
if(-not $state.ContainsKey('sent')){$state.sent=[pscustomobject]@{}};if(-not $state.ContainsKey('downloaded')){$state.downloaded=[pscustomobject]@{}}
$sent=@{};foreach($p in $state.sent.PSObject.Properties){$sent[$p.Name]=[string]$p.Value}
$downloaded=@{};foreach($p in $state.downloaded.PSObject.Properties){$downloaded[$p.Name]=[string]$p.Value}
$report=New-Object 'Collections.Generic.List[object]'
function Add-BridgeResult([string]$Owner,[int]$Row,[string]$CaseId,[string]$Result,[string]$Detail){$report.Add([pscustomobject]@{Time=(Get-Date -Format 's');Owner=$Owner;Row=$Row;CaseID=$CaseId;Result=$Result;Details=$Detail});Write-Host ($Result+' '+$CaseId+' '+$Detail)}
function Save-BridgeState{Write-PCPLJson $statePath @{sent=$sent;downloaded=$downloaded}}
function Connect-Bridge{
 $credentialPath=Join-Path $env:LOCALAPPDATA ('PCPL_MobileBridge\'+(Get-PCPLHash $allocation.ToLowerInvariant())+'.xml')
 if(-not(Test-Path -LiteralPath $credentialPath)){throw 'Run INSTALL_BRIDGE.cmd as this Windows user to save the PCPL office sign-in.'}
 $credential=Import-Clixml -LiteralPath $credentialPath;$script:password=$credential.GetNetworkCredential().Password
 try{$session=New-Object Microsoft.PowerShell.Commands.WebRequestSession;$identity=Invoke-RestMethod -Uri ($origin+'/api/auth/login') -Method Post -ContentType 'application/json' -Headers $headers -WebSession $session -TimeoutSec 60 -Body (@{login=$credential.UserName;pin=$script:password}|ConvertTo-Json -Compress)
  if($identity.role -ne 'admin'){throw 'Office admin access is required'};$script:webSession=$session
 }finally{$script:password=$null;$credential=$null}
}
function Invoke-BridgeApi([string]$Path,$Body=$null){
 $options=@{Uri=($origin+$Path);Headers=$headers;WebSession=$script:webSession;TimeoutSec=90;Method='Get'}
 if($null -ne $Body){$options.Method='Post';$options.ContentType='application/json; charset=utf-8';$options.Body=[Text.Encoding]::UTF8.GetBytes(($Body|ConvertTo-Json -Depth 30 -Compress))}
 try{return Invoke-RestMethod @options}catch{if($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 401){Connect-Bridge;$options.WebSession=$script:webSession;return Invoke-RestMethod @options};throw}
}
function Download-BridgeVisit($Visit,$CaseIndex,[bool]$SourceComplete){
 $id=[string]$Visit.id;if($id -notmatch '^[A-Za-z0-9_-]{8,80}$'){throw 'Unexpected visit ID'}
 $version=([string]$Visit.revision)+'|'+[string]$Visit.serverAt+'|month-engineer-case-v1|'+[string]$settings.visitFolder;if($downloaded.ContainsKey($id) -and $downloaded[$id] -ceq $version){return}
 $caseId=([string]$Visit.fields.caseId).Trim();if(-not $caseId){Add-BridgeResult '' 0 $id 'REVIEW' 'App visit has no Allocation Case ID; visible in app dashboard.';return}
 $relativeFolder=Get-PCPLVisitRelativeFolder $Visit
 $folder=Join-Path ([string]$settings.visitFolder) $relativeFolder;if(($folder.Length+50) -gt 250){throw 'Visit path is too long. Use a shorter shared base folder.'};[void][IO.Directory]::CreateDirectory($folder)
 $legacyFolders=@((Join-Path $allocation ('Site_Visits\'+$id+'\revision_'+[string]$Visit.revision)))
 if($settings.previousVisitFolder){$legacyFolders+=Join-Path ([string]$settings.previousVisitFolder) ($id+'\revision_'+[string]$Visit.revision)}
 foreach($photo in @($Visit.photos)){
  $photoId=[string]$photo.id;if($photoId -notmatch '^[A-Za-z0-9_-]{8,80}$'){throw 'Unexpected photo ID'}
  $path=Join-Path $folder ($photoId+'.jpg');if(Test-Path -LiteralPath $path){if((Get-Item -LiteralPath $path).Length -gt 0){continue}}
  foreach($legacyFolder in $legacyFolders){$legacyPhoto=Join-Path $legacyFolder ($photoId+'.jpg');if(Test-Path -LiteralPath $legacyPhoto){Copy-PCPLShared $legacyPhoto $path;break}}
  if((Test-Path -LiteralPath $path) -and (Get-Item -LiteralPath $path).Length -gt 0){continue}
  $temporary=$path+'.download';try{Invoke-WebRequest -UseBasicParsing -Uri ($origin+'/api/photos/'+[Uri]::EscapeDataString($photoId)+'?visit='+[Uri]::EscapeDataString($id)) -WebSession $script:webSession -Headers $headers -TimeoutSec 90 -OutFile $temporary
   if((Get-Item -LiteralPath $temporary).Length -lt 1){throw 'Photo download is empty'};Move-Item -LiteralPath $temporary -Destination $path -Force
  }finally{if(Test-Path -LiteralPath $temporary){Remove-Item -LiteralPath $temporary -Force}}
 }
 Write-PCPLJson (Join-Path $folder 'Visit_Data.json') $Visit
 $encode={param($x)[Net.WebUtility]::HtmlEncode([string]$x)}
 $html='<!doctype html><html><head><meta charset="utf-8"><title>PCPL Engineer Visit</title><style>body{font:16px Segoe UI,Arial;margin:32px;color:#163c32}table{border-collapse:collapse;width:100%}th,td{padding:9px;border:1px solid #ddd;text-align:left;vertical-align:top;white-space:pre-wrap}img{max-width:900px;width:100%;margin:10px 0}h1{font-size:24px}@media print{img{max-height:700px;object-fit:contain}tr{break-inside:avoid}}</style></head><body><h1>PCPL Engineer Visit</h1><p>Case ID: '+(& $encode $caseId)+'</p><p>Received: '+(& $encode $Visit.serverAt)+'</p><table>'
 foreach($f in $Visit.fields.PSObject.Properties){$html+='<tr><th>'+(& $encode $f.Name)+'</th><td>'+(& $encode $f.Value)+'</td></tr>'};$html+='</table>'
 if(@($Visit.rooms).Count){$html+='<h2>Room measurements</h2><table><tr><th>Room</th><th>Length (m)</th><th>Width (m)</th></tr>';foreach($room in @($Visit.rooms)){$html+='<tr><td>'+(& $encode $room.name)+'</td><td>'+(& $encode $room.length)+'</td><td>'+(& $encode $room.width)+'</td></tr>'};$html+='</table>'}
 foreach($photo in @($Visit.photos)){$html+='<h2>'+(& $encode $photo.category)+'</h2><img alt="Visit photo" src="'+(& $encode ($photo.id+'.jpg'))+'">'};$html+='</body></html>'
 [IO.File]::WriteAllText((Join-Path $folder 'Open_Visit.html'),$html,[Text.UTF8Encoding]::new($false))
 if(-not $SourceComplete -or -not $CaseIndex.ContainsKey($caseId) -or $CaseIndex[$caseId].Count -ne 1){Add-BridgeResult '' 0 $caseId 'REVIEW' 'Data/photos saved; no unique readable Allocation row matched. Workbook return retained for retry.';return}
 $identity=Get-PCPLReturnIdentity $Visit ($CaseIndex[$caseId][0].fields.engineerMobile)
 if(-not $identity.sender){Add-BridgeResult '' 0 $caseId 'REVIEW' 'Submitting account mobile is unavailable. Data/photos saved; awaiting app sender metadata.';return}
 if(-not $identity.matched){Add-BridgeResult '' 0 $caseId 'REVIEW' ('Submitting mobile '+$identity.sender+' differs from saved Allocation mobile '+$identity.expected+'. Data/photos saved; workbook retained.');return}
 $sender=$identity.sender
 $folderRelative='';if($folder -match '[\\/](Site_Visits[\\/][A-Za-z0-9_-]{8,80}[\\/]revision_[0-9]+)$'){$folderRelative=$Matches[1]}
 $packet=@{storageLayout='month-engineer-case-v1';storageRelative=$relativeFolder;folderRelative=$folderRelative;caseId=$caseId;visitId=$id;revision=$Visit.revision;visitDate=[string]$Visit.fields.visitDate;engineerMobile=$sender;folder=$folder;serverAt=[string]$Visit.serverAt}
 Write-PCPLJson (Join-Path $bridgeRoot ('Inbox\'+$id+'_r'+[string]$Visit.revision+'.json')) $packet
 $downloaded[$id]=$version;Save-BridgeState;Add-BridgeResult '' 0 $caseId 'DOWNLOADED' 'Data and all photos saved. Workbook update queued.'
}
function Apply-ClosedOfficeReturns($Records){
 $inbox=Join-Path $bridgeRoot 'Inbox';if(-not(Test-Path -LiteralPath $inbox)){return};$pending=@(Get-ChildItem -LiteralPath $inbox -Filter '*.json'|ForEach-Object {Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8|ConvertFrom-Json});if(-not $pending.Count){return}
 $app=$null
 try{
  foreach($source in $ac.sources){$guard=$null;$book=$null
   try{
    $ids=@{};foreach($record in $Records){if($record.owner -eq $source.owner -and $record.fields.caseId){$ids[[string]$record.fields.caseId]=$true}};if(-not @($pending|Where-Object {$ids.ContainsKey([string]$_.caseId)}).Count){continue}
    # Same lock as Run_PCPL.ps1: open offices apply their own inbox after Ctrl+S.
    $lockPath=Join-Path $allocation ('.Office_'+[string]$source.owner+'.lock')
    try{$guard=[IO.File]::Open($lockPath,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)}catch{continue}
    if(-not $app){$app=New-Object -ComObject Excel.Application;$app.Visible=$false;$app.DisplayAlerts=$false;$app.EnableEvents=$false;$app.AutomationSecurity=3;$app.AskToUpdateLinks=$false}
    $book=$app.Workbooks.Open([string](Join-Path $allocation $source.file),0,$false)
    if($book.ReadOnly){Add-BridgeResult $source.owner 0 '' 'WAITING' 'Workbook is open elsewhere; return retained for retry.';continue}
    Invoke-PCPLVisitInbox -Book $book -Sheet ($book.Worksheets.Item('Allocation')) -Owner ([string]$source.owner) -AllocationRoot $allocation
   }catch{Add-BridgeResult $source.owner 0 '' 'RETURN RETRY' 'Workbook update postponed. Check the office workbook and retry.'}
   finally{if($book){try{$book.Close($false)}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book);$book=$null};if($guard){$guard.Dispose()}}
  }
 }finally{if($app){try{$app.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)};[GC]::Collect();[GC]::WaitForPendingFinalizers()}
}
$lock=$null
try{
 $lock=[IO.File]::Open((Join-Path $bridgeRoot '.bridge.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
 if(-not $ValidateOnly){Connect-Bridge;if($TestConnection){Write-Host 'PCPL office sign-in succeeded. No cases sent.';exit 0}}
 $stop=Join-Path $bridgeRoot 'STOP.flag';if(Test-Path -LiteralPath $stop){Remove-Item -LiteralPath $stop}
 do{
  $report.Clear()
  try{
   $records=New-Object 'Collections.Generic.List[object]';$counts=@{};$caseIndex=@{};$sourceReadErrors=0
   foreach($source in $ac.sources){try{foreach($record in @(Read-PCPLAllocation $allocation $ac $source)){$records.Add($record);$key=[string]$record.fields.caseId;if($key){if(-not $counts.ContainsKey($key)){$counts[$key]=0};$counts[$key]++;if(-not $caseIndex.ContainsKey($key)){$caseIndex[$key]=@()};$caseIndex[$key]+=$record}}}catch{$sourceReadErrors++;Add-BridgeResult $source.owner 0 '' 'READ RETRY' 'Saved workbook could not be read or headings differ. No rows sent from this workbook.'}}
   if($sourceReadErrors){Add-BridgeResult '' 0 '' 'WAITING' 'One or more source workbooks were unreadable. Sending postponed until all sources can be checked for duplicate IDs.'}
   foreach($record in $records){if($sourceReadErrors){continue};$f=$record.fields;$caseId=[string]$f.caseId
    if(-not $caseId){Add-BridgeResult $record.owner $record.row '' 'BLOCKED' 'Missing Case ID. Open using START_<office>.cmd, wait, and save.';continue}
    if($counts[$caseId] -ne 1){Add-BridgeResult $record.owner $record.row $caseId 'BLOCKED' 'Duplicate Case ID in Allocation sources.';continue}
    if($record.status -notin @('','VISIT PENDING','VISIT FOR TOMORROW','VISIT ISSUE') -or $record.dataReceived -eq 'Y'){continue}
    $missing=@('customer','bank','address','engineerMobile')|Where-Object {[string]::IsNullOrWhiteSpace([string]$f[$_])}
    if($missing){Add-BridgeResult $record.owner $record.row $caseId 'BLOCKED' ('Missing '+($missing -join ', '));continue}
    if($sent.ContainsKey($caseId) -and $sent[$caseId] -ceq $record.signature){Add-BridgeResult $record.owner $record.row $caseId 'ASSIGNED' 'Already acknowledged by app.';continue}
    if($ValidateOnly){Add-BridgeResult $record.owner $record.row $caseId 'READY' 'Valid saved Allocation row. No network action.';continue}
    try{$answer=Invoke-BridgeApi '/api/assignments' @{cases=@($f)}
     if(@($answer.errors).Count){Add-BridgeResult $record.owner $record.row $caseId 'BLOCKED' (@($answer.errors) -join ' ');continue}
     $result=@($answer.results|Where-Object {$_.caseId -ceq $caseId})
     if($result.Count -ne 1 -or -not $result[0].matched){Add-BridgeResult $record.owner $record.row $caseId 'REVIEW' 'Case already exists in app with different details/engineer. No overwrite; review in office dashboard.';continue}
     $sent[$caseId]=$record.signature;Save-BridgeState;Add-BridgeResult $record.owner $record.row $caseId 'ASSIGNED' 'Engineer assignment acknowledged by app.'
    }catch{Add-BridgeResult $record.owner $record.row $caseId 'SEND RETRY' 'Connection failed. Case retained for next cycle.'}
   }
   if(-not $ValidateOnly){
    $cursor='';do{$path='/api/bridge/received';if($cursor){$path+='?cursor='+[Uri]::EscapeDataString($cursor)};$page=Invoke-BridgeApi $path;foreach($visit in @($page.items)){Download-BridgeVisit $visit $caseIndex ($sourceReadErrors -eq 0)};$cursor=[string]$page.next}while($cursor)
    Apply-ClosedOfficeReturns $records
   }
  }catch{Add-BridgeResult '' 0 '' 'CYCLE RETRY' 'Office connection unavailable. Saved work and pending returns retained.'}
  $report|Export-Csv -LiteralPath (Join-Path $bridgeRoot 'Bridge_Status.csv') -NoTypeInformation -Encoding UTF8
  if($Once -or $ValidateOnly){break};Write-Host ('Next cycle in '+$settings.intervalSeconds+' seconds. Keep this window open.')
  for($wait=0;$wait -lt [int]$settings.intervalSeconds;$wait++){if(Test-Path -LiteralPath $stop){break};Start-Sleep -Seconds 1}
 }while(-not(Test-Path -LiteralPath $stop))
}catch{Write-Host ('Bridge stopped: '+$_.Exception.Message);exit 1}
finally{if($lock){$lock.Dispose()};$password=$null;$webSession=$null}
