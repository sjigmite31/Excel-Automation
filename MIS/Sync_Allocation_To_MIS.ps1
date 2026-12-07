# Windows PowerShell 5.1 / Excel 2010. Called inside the MIS controller, before source import.
function Invoke-PCPLAllocationSync([string]$ControlRoot,[string]$DataRoot){
 $ErrorActionPreference='Stop'
 . (Join-Path $ControlRoot 'Sync_Excel_Helpers.ps1')
 $settings=Get-Content -LiteralPath (Join-Path $ControlRoot 'Allocation_Sync_Settings.json') -Raw|ConvertFrom-Json
 if(-not $settings.enabled){return 'Allocation sync disabled'}
 $allocation=[string]$settings.allocationFolder
 if(-not [IO.Path]::IsPathRooted($allocation)){$allocation=[IO.Path]::GetFullPath((Join-Path $ControlRoot $allocation))}
 $ac=Get-Content -LiteralPath (Join-Path $allocation 'config.json') -Raw|ConvertFrom-Json
 $mc=Get-Content -LiteralPath (Join-Path $DataRoot 'config.json') -Raw|ConvertFrom-Json
 $plan=Get-Content -LiteralPath (Join-Path $ControlRoot 'Sync_Plan.json') -Raw|ConvertFrom-Json
 $period=Get-Content -LiteralPath (Join-Path $ControlRoot 'Month_State.json') -Raw|ConvertFrom-Json
 if(Test-Path -LiteralPath (Join-Path $ControlRoot 'Month_Transition.json')){throw 'Monthly switch in progress; allocation sync postponed.'}
 $statePath=Join-Path $ControlRoot 'Allocation_Sync_State.json';$state=[pscustomobject]@{signature='';links=@{}}
 if(Test-Path -LiteralPath $statePath){$state=Get-Content -LiteralPath $statePath -Raw|ConvertFrom-Json}
 $links=@{};if($state.links -is [Collections.IDictionary]){$links=$state.links}else{foreach($prop in $state.links.PSObject.Properties){$links[$prop.Name]=$prop.Value}}
 $resolutionPath=Join-Path $ControlRoot 'Sync_Resolutions.csv';$resolutions=@{}
 foreach($r in @(Import-Csv -LiteralPath $resolutionPath)){if($r.CaseID){if($resolutions.ContainsKey($r.CaseID)){throw 'Duplicate CaseID in Sync_Resolutions.csv'};$resolutions[$r.CaseID]=$r}}
 function Norm($v){return (([string]$v).ToUpperInvariant() -replace '[^A-Z0-9]','')}
 function Empty($v){return [string]::IsNullOrWhiteSpace([string]$v)}
 function Empty-Slot($values){foreach($c in @((1..13)+(15..21)+(23..44))){if(-not(Empty $values[$c-1])){return $false}};return $true}
 function Equal($a,$b){
  if((Empty $a) -and (Empty $b)){return $true}
  if($a -is [ValueType] -and $b -is [ValueType]){return [Math]::Abs(([double]$a)-([double]$b)) -lt 0.00000001}
  return ([string]$a).Trim() -ceq ([string]$b).Trim()
 }
 function File-Signature([string]$path){$f=Get-Item -LiteralPath $path;return ($path+'|'+$f.Length+'|'+$f.LastWriteTimeUtc.Ticks)}
 $signature=(@($period.key)+@($ac.sources|ForEach-Object {File-Signature (Join-Path $allocation $_.file)})+@($mc.sources|ForEach-Object {File-Signature (Join-Path $DataRoot $_.file)})+@((Get-FileHash -LiteralPath $resolutionPath -Algorithm SHA256).Hash)) -join ';'
 if($state.signature -ceq $signature){return 'Allocation sync: unchanged; see Allocation_Sync_Report.csv for pending items'}
 $issues=New-Object 'Collections.Generic.List[object]';$changed=0;$inserted=0;$matched=0
 function Issue($owner,$row,$id,$level,$message){$issues.Add([pscustomobject]@{Time=(Get-Date -Format 's');Owner=$owner;AllocationRow=$row;CaseID=$id;Result=$level;Details=$message})}
 function Date-Value($v,[string]$label,$record){
  if(Empty $v){return $null}
  if($v -is [ValueType] -and $v -isnot [bool]){if([double]$v -ge 1 -and [double]$v -lt 2958466){return [Math]::Floor([double]$v)}}
  $d=[datetime]::MinValue
  $formats=[string[]]@('d.M.yy','d.M.yyyy','d-M-yy','d-M-yyyy','d/M/yy','d/M/yyyy','yyyy-MM-dd')
  if([datetime]::TryParseExact(([string]$v).Trim(),$formats,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$d)){return $d.ToOADate()}
  Issue $record.owner $record.row $record.id 'WARNING' ($label+' is not a date; target retained. Value: '+$v);return $null
 }
 function Time-Value($v,$record){
  if(Empty $v){return $null};if($v -is [ValueType] -and $v -isnot [bool]){if([double]$v -ge 0 -and [double]$v -lt 1){return [double]$v}}
  $t=([string]$v).Trim().ToUpperInvariant().Replace('.',':')
  if($t -match '^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$'){
   $h=[int]$Matches[1];$min=[int]$Matches[2];$sec=0;if($Matches[3]){$sec=[int]$Matches[3]};$ap=$Matches[4]
   if($min -lt 60 -and $sec -lt 60 -and $h -lt 24 -and ((-not $ap) -or ($h -ge 1 -and $h -le 12))){if($ap){$h=$h%12;if($ap -eq 'PM'){$h+=12}};return ($h*3600+$min*60+$sec)/86400.0}
  }
  Issue $record.owner $record.row $record.id 'WARNING' 'Initiation time is invalid; target retained';return $null
 }
 # File.Replace requires the edited stage and live MIS workbook on the same volume.
 # Keep staging in the active MIS data folder (also after monthly rollover), not Windows TEMP.
 $temp=Join-Path $DataRoot ('.PCPL_SYNC_'+[guid]::NewGuid().ToString('N'));[void](New-Item -ItemType Directory -Path $temp)
 Write-Host ('Allocation sync: staging on MIS drive: '+$temp)
 $app=$null;$book=$null;$locks=New-Object 'Collections.Generic.List[object]';$books=New-Object 'Collections.Generic.List[object]';$published=New-Object 'Collections.Generic.List[object]';$guard=$null
 try{
  $guard=New-Object IO.FileStream((Join-Path $ControlRoot '.allocation-sync.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
  $app=New-Object -ComObject Excel.Application;$app.Visible=$false;$app.DisplayAlerts=$false;$app.EnableEvents=$false;$app.AutomationSecurity=3;$app.AskToUpdateLinks=$false
  $records=New-Object 'Collections.Generic.List[object]';$idCounts=@{};$readStamps=New-Object 'Collections.Generic.List[string]'
  foreach($src in $ac.sources){
   $path=Join-Path $allocation $src.file;$stamp=File-Signature $path;$readStamps.Add($stamp);$copy=Join-Path $temp ($src.owner+'_allocation.xlsx');$stream=$null;$out=$null
   try{$stream=New-Object IO.FileStream($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete));$out=[IO.File]::Create($copy);$stream.CopyTo($out)}finally{if($out){$out.Dispose()};if($stream){$stream.Dispose()}}
   if((File-Signature $path) -cne $stamp){throw ($src.owner+' allocation changed while reading; retry next cycle')}
   $book=$app.Workbooks.Open([string]$copy,0,$true);$sheet=$book.Worksheets.Item('Allocation');$head=Read-Cells $sheet 'A1:AH1'
   for($c=1;$c -le 34;$c++){if([string]$head.GetValue(1,$c) -cne [string]$ac.headers[$c-1]){throw ($src.owner+': allocation layout changed')}}
   $raw=Read-Cells $sheet ('A2:AH'+([int]$ac.capacity+1))
   for($r=1;$r -le [int]$ac.capacity;$r++){
    $v=New-Object 'object[]' 34;for($c=1;$c -le 34;$c++){$v[$c-1]=$raw.GetValue($r,$c)}
    if((Empty $v[4]) -and (Empty $v[24]) -and (Empty $v[5])){continue}
    $id=([string]$v[24]).Trim();$record=[pscustomobject]@{owner=[string]$src.owner;row=($r+1);id=$id;values=$v};$records.Add($record)
    if($id){if(-not $idCounts.ContainsKey($id)){$idCounts[$id]=0};$idCounts[$id]++}
   }
   $book.Close($false);$book=$null
  }
  # All MIS source edits are staged and published together. Editing a live MIS file postpones this cycle.
  foreach($src in $mc.sources){
   $path=Join-Path $DataRoot $src.file
   try{$stream=New-Object IO.FileStream($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::None)}catch{throw ('Save and close MIS back-office '+$src.owner+'; enter cases in Allocation. Sync will retry.')}
   $locks.Add($stream);$copy=Join-Path $temp ([IO.Path]::GetFileName($path));$out=[IO.File]::Create($copy);try{$stream.CopyTo($out)}finally{$out.Dispose()}
   $wb=$app.Workbooks.Open([string]$copy,0,$false);if($wb.ReadOnly){$wb.Close($false);throw 'Staged MIS workbook opened read-only'}
   $books.Add([pscustomobject]@{owner=[string]$src.owner;source=$src;path=$path;stage=$copy;book=$wb;dirty=$false;originalStamp=(File-Signature $path);sourceStream=$stream})
  }
  $allRows=New-Object 'Collections.Generic.List[object]';$byId=@{};$byBank=@{}
  foreach($entry in $books){foreach($bank in $entry.source.sheets){
   $sheet=$entry.book.Worksheets.Item([string]$bank);$raw=Read-Cells $sheet ('A2:AR'+$mc.capacityRow);$rows=New-Object 'Collections.Generic.List[object]';$byBank[$entry.owner+'|'+$bank]=$rows
   for($r=1;$r -lt [int]$mc.capacityRow;$r++){
    $values=New-Object 'object[]' 44;for($c=1;$c -le 44;$c++){$values[$c-1]=$raw.GetValue($r,$c)}
    $item=[pscustomobject]@{entry=$entry;bank=[string]$bank;row=($r+1);sheet=$sheet;v=$values};$rows.Add($item)
    if(-not(Empty $values[0])){$allRows.Add($item)}
    $key=([string]$values[22]).Trim();if($key){if(-not $byId.ContainsKey($key)){$byId[$key]=New-Object 'Collections.Generic.List[object]'};$byId[$key].Add($item)}
   }
  }}
  foreach($rec in $records){
   $v=$rec.values;$id=$rec.id;$owner=$rec.owner
   if(Empty $v[3]){Issue $owner $rec.row $id 'WARNING' 'Product / Case Type is blank in Allocation'}
   if(-not $id){Issue $owner $rec.row '' 'BLOCKED' 'Case ID missing. Open this allocation using START_<office>.cmd, wait for column Y, then save.';continue}
   if($idCounts[$id] -ne 1){Issue $owner $rec.row $id 'BLOCKED' 'Duplicate Allocation Case ID; no entry written';continue}
   if((Empty $v[4]) -or (Empty $v[5]) -or (Empty $v[23])){Issue $owner $rec.row $id 'BLOCKED' 'Customer, property address and bank are required';continue}
   $route=@($plan.routes|Where-Object {$_.owner -eq $owner -and $_.bank -ieq ([string]$v[23]).Trim()})
   if($route.Count -ne 1){Issue $owner $rec.row $id 'BLOCKED' ('Bank not mapped: '+$v[23]);continue}
   $bank=[string]$route[0].sheet;$target=$null;$isNew=$false;$resolution=$null
   if($resolutions.ContainsKey($id)){$resolution=$resolutions[$id];if($resolution.Action -notin @('LINK','NEW','SKIP')){Issue $owner $rec.row $id 'BLOCKED' 'Resolution Action must be LINK, NEW or SKIP';continue};if($resolution.Action -eq 'SKIP'){Issue $owner $rec.row $id 'SKIPPED' 'Excluded by Sync_Resolutions.csv';continue}}
   if($byId.ContainsKey($id)){
    if($byId[$id].Count -ne 1){Issue $owner $rec.row $id 'BLOCKED' 'Case ID occurs more than once in MIS';continue};$target=$byId[$id][0]
    if($target.entry.owner -ne $owner -or $target.bank -ne $bank){Issue $owner $rec.row $id 'BLOCKED' 'Linked case bank/owner changed. Resolve the bank classification before sync.';continue}
   }elseif($links.ContainsKey($id) -and $links[$id].month -ne $period.key){Issue $owner $rec.row $id 'ARCHIVED' 'Completed case remains in previous month; no duplicate created. Historical corrections require review.';continue}
   elseif($resolution -and $resolution.Action -eq 'LINK'){
    $choice=@($allRows|Where-Object {$_.entry.owner -eq $resolution.Owner -and $_.bank -eq $resolution.BankSheet -and [string]$_.v[0] -ceq [string]$resolution.MISRefNo})
    if($choice.Count -ne 1 -or $resolution.Owner -ne $owner -or $resolution.BankSheet -ne $bank){Issue $owner $rec.row $id 'BLOCKED' 'LINK resolution must identify one row in the correctly classified bank';continue};$target=$choice[0]
    if((Norm $target.v[3]) -ne (Norm $v[4]) -or (Norm $target.v[4]) -ne (Norm $v[5])){Issue $owner $rec.row $id 'BLOCKED' 'LINK customer/property does not match; align details before linking';continue}
   }else{
    # Any identical LAN anywhere, or identical customer within this bank, needs matching/review before insertion.
    $lan=Norm $v[2];$name=Norm $v[4];$address=Norm $v[5]
    $candidates=@($allRows|Where-Object {($lan -and (Norm $_.v[1]) -eq $lan) -or ($_.entry.owner -eq $owner -and $_.bank -eq $bank -and (Norm $_.v[3]) -eq $name)})
    $exact=@($candidates|Where-Object {$_.entry.owner -eq $owner -and $_.bank -eq $bank -and (Norm $_.v[3]) -eq $name -and (Norm $_.v[4]) -eq $address})
    if($exact.Count -eq 1){$target=$exact[0]}
    elseif($candidates.Count -gt 0 -and -not($resolution -and $resolution.Action -eq 'NEW')){
     $summary=($candidates|ForEach-Object {$_.entry.owner+'/'+$_.bank+'/Ref '+$_.v[0]}) -join '; '
     Issue $owner $rec.row $id 'REVIEW' ('Possible existing case: '+$summary+'. Correct bank/details or provide LINK/NEW resolution.');continue
    }
    if(-not $target){
     $init=Date-Value $v[9] 'Initiation Date' $rec
     if($init -and [datetime]::FromOADate($init).ToString('yyyy-MM') -lt $period.key){Issue $owner $rec.row $id 'REVIEW' 'Unlinked case initiated in an older month; not re-created in current month';continue}
     if(-not $init){Issue $owner $rec.row $id 'BLOCKED' 'Valid Initiation Date required for a new case';continue}
     $empty=@($byBank[$owner+'|'+$bank]|Where-Object {Empty-Slot $_.v})
     if(-not $empty.Count){Issue $owner $rec.row $id 'BLOCKED' 'MIS bank capacity reached; no records truncated';continue}
     $target=$empty[0];$isNew=$true
    }
   }
   if(-not(Empty $target.v[22]) -and [string]$target.v[22] -cne $id){Issue $owner $rec.row $id 'BLOCKED' 'MIS entry is already linked to another Case ID';continue}
   $status=([string]$v[25]).Trim().ToUpperInvariant() -replace '\s+',' '
   $statusMap=@{'VISIT SCHEDULED'='VISIT FOR TOMORROW';'REPORT IN PROGRESS'='REPORT IS IN PROCESS';'REPORT SENT'='REPORT SUBMITTED';'CANCELLED'='CANCELLED / RETURNED';'CANCELED'='CANCELLED / RETURNED';'RETURNED'='CANCELLED / RETURNED'}
   if($statusMap.ContainsKey($status)){$status=$statusMap[$status]}
   $valid=@('VISIT PENDING','VISIT FOR TOMORROW','VISIT ISSUE','VISIT DONE','REPORT IS IN PROCESS','REPORT IN CHECKING','REPORT FOR SIGN','REPORT SUBMITTED','HOLD FOR QUERY OR DOCUMENTS','CANCELLED / RETURNED')
   if($status -and $status -notin $valid){Issue $owner $rec.row $id 'BLOCKED' ('Unknown allocation status: '+$status);continue}
   $desired=@{2=$v[2];3=$v[3];4=$v[4];5=$v[5];6=$v[6];7=(Date-Value $v[11] 'Documents Received Date' $rec);8=(Date-Value $v[9] 'Initiation Date' $rec);9=(Time-Value $v[10] $rec);12=(Date-Value $v[20] 'Bank Submission Date' $rec);13=$status;15=$v[13];17=$v[14];18=$v[18];19=$v[19]}
   $visit=Date-Value $v[12] 'Date of Visit' $rec
   if($status -in @('VISIT DONE','REPORT IS IN PROCESS','REPORT IN CHECKING','REPORT FOR SIGN','REPORT SUBMITTED')){
    if($visit -and $visit -le [datetime]::Today.ToOADate()){$desired[11]=$visit}elseif($visit){Issue $owner $rec.row $id 'WARNING' 'Future visit date retained as planned visit only'}
   }
   # Preserve all Allocation-only fields in additional MIS columns; original A:V layout remains intact.
   $extra=@{23=$id;24=$v[7];25=$v[8];26=$v[15];27=$v[16];28=$v[21];29=$v[22];30=$v[23];31=$v[25];32=(Date-Value $v[26] 'Maker Allocation Date' $rec);33=(Date-Value $v[27] 'Checker Allocation Date' $rec);34=$v[28];35=$v[29];36=(Date-Value $v[30] 'Revised Submission Date' $rec);37=(Date-Value $v[31] 'Closure Date' $rec);38=$v[32];39=$owner;40=$v[1];41=$visit}
   foreach($c in $extra.Keys){$desired[$c]=$extra[$c]}
   $baseline=@{};if(-not(Empty $target.v[42])){try{$b=[string]$target.v[42]|ConvertFrom-Json;foreach($prop in $b.PSObject.Properties){$baseline[[string]$prop.Name]=$prop.Value}}catch{Issue $owner $rec.row $id 'BLOCKED' 'Sync baseline is unreadable; target retained';continue}}
   # Initial historical linking may fill blanks, but never silently overwrite existing different values.
   $initialConflict=$false
   if(-not $isNew -and (Empty $target.v[22])){
    foreach($c in $desired.Keys){if($c -gt 22 -or (Empty $desired[$c])){continue};if(-not(Empty $target.v[$c-1]) -and -not(Equal $target.v[$c-1] $desired[$c])){$initialConflict=$true;Issue $owner $rec.row $id 'REVIEW' ('Existing MIS column '+$c+' differs; align values before first link')}}
   }
   if($initialConflict){continue}
   if($isNew){
    $max=0;foreach($other in $byBank[$owner+'|'+$bank]){if([string]$other.v[0] -match '^\d+$'){$max=[Math]::Max($max,[int]$other.v[0])}}
    $target.sheet.Cells.Item($target.row,1).Value2=([double]($max+1));$target.v[0]=[double]($max+1);$target.entry.dirty=$true
    foreach($c in @(14,22)){$formula=[string]$target.sheet.Cells.Item($target.row,$c).Formula;if(-not $formula.StartsWith('=')){throw 'TAT formula missing in new MIS row'}}
    $allRows.Add($target);$inserted++
   }else{$matched++}
   foreach($c in @($desired.Keys)){
    $incoming=$desired[$c];$current=$target.v[$c-1]
    if($incoming -is [string] -and $incoming.Length -gt 32767){throw ('Allocation field exceeds Excel cell capacity: '+$id)}
    if(Empty $incoming){continue} # Clearing Allocation does not erase historical/manual MIS values.
    $apply=$false
    if($isNew -or -not $baseline.ContainsKey([string]$c)){$apply=(Empty $current) -or (Equal $current $incoming)}
    else{
     $b=$baseline[[string]$c]
     if(Equal $incoming $b.source){$apply=$false}
     elseif((Equal $current $b.dest) -or (Equal $current $incoming)){$apply=$true}
     else{Issue $owner $rec.row $id 'CONFLICT' ('Both systems changed column '+$c+'; MIS retained. Set MIS to intended Allocation value to resolve.');continue}
    }
    if($apply -and -not(Equal $current $incoming)){if($incoming -is [string]){$target.sheet.Cells.Item($target.row,[int]$c).NumberFormat='@'};Write-Cells $target.sheet ($target.sheet.Cells.Item($target.row,[int]$c).Address($false,$false)) $incoming;$target.v[$c-1]=$incoming;$target.entry.dirty=$true;$changed++}
    $baseline[[string]$c]=@{source=$incoming;dest=$target.v[$c-1]}
   }
   $json=$baseline|ConvertTo-Json -Depth 8 -Compress
   if($json.Length -gt 32000){throw 'Case baseline exceeds Excel cell capacity'}
   if([string]$target.v[42] -cne $json){Write-Cells $target.sheet ('AQ'+$target.row) $json;$target.entry.dirty=$true}
   if($target.entry.dirty){$target.sheet.Cells.Item($target.row,42).Value2=(Get-Date).ToOADate()}
   if(Empty $target.v[43]){$target.sheet.Cells.Item($target.row,44).Value2=[string]$period.key;$target.entry.dirty=$true}
   if(-not $byId.ContainsKey($id)){$byId[$id]=New-Object 'Collections.Generic.List[object]';$byId[$id].Add($target)}
   $links[$id]=@{month=[string]$period.key;owner=$owner;bank=$bank;ref=[string]$target.v[0]}
   Issue $owner $rec.row $id 'SYNCED' ($owner+'/'+$bank+'/Ref '+$target.v[0])
  }
  $backup=Join-Path $DataRoot ('Backups\Allocation_Sync_'+(Get-Date -Format 'yyyyMMdd_HHmmss')+'_'+[guid]::NewGuid().ToString('N').Substring(0,6))
  foreach($entry in $books){
   if($entry.dirty){
    $entry.book.CheckCompatibility=$false;$app.Calculate();$entry.book.Save()
   }
   $entry.book.Close($false);$entry.book=$null
   if($entry.dirty){
    if(-not(Test-Path -LiteralPath $backup)){[void](New-Item -ItemType Directory -Path $backup -Force)}
    $entry.sourceStream.Position=0;$backupStream=[IO.File]::Create((Join-Path $backup ([IO.Path]::GetFileName($entry.path))))
    try{$entry.sourceStream.CopyTo($backupStream)}finally{$backupStream.Dispose()}
    # Reopen the saved stage and check all newly written IDs before publication.
    $book=$app.Workbooks.Open([string]$entry.stage,0,$true)
    foreach($rec in $records){if($rec.id -and $byId.ContainsKey($rec.id)){$t=$byId[$rec.id][0];if($t.entry.owner -eq $entry.owner -and [string]$book.Worksheets.Item($t.bank).Cells.Item($t.row,23).Value2 -cne $rec.id){throw 'Saved case ID verification failed'}}}
    foreach($t in $allRows){if($t.entry.owner -eq $entry.owner -and -not(Empty $t.v[22])){
     $saved=$book.Worksheets.Item($t.bank)
     if(-not(Equal ($saved.Cells.Item($t.row,1).Value2) $t.v[0])){throw 'Saved Ref No. verification failed'}
     foreach($c in @((1..13)+(15..21)+(23..41))){if(-not(Equal ($saved.Cells.Item($t.row,$c).Value2) $t.v[$c-1])){throw ('Saved value verification failed: '+$t.bank+' row '+$t.row+' column '+$c)}}
     if(-not $saved.Cells.Item($t.row,14).HasFormula -or -not $saved.Cells.Item($t.row,22).HasFormula){throw 'Saved TAT formula verification failed'}
    }}
    $book.Close($false);$book=$null
   }
  }
  # The same controller owns monthly switching. No live MIS edits could occur while these read locks were held.
  foreach($stream in $locks){$stream.Dispose()};$locks.Clear()
  foreach($entry in $books){if($entry.dirty){if((File-Signature $entry.path) -cne $entry.originalStamp){throw ('MIS changed before publication: '+$entry.owner)};$rollback=Join-Path $backup ('rollback_'+[IO.Path]::GetFileName($entry.path));[IO.File]::Replace($entry.stage,$entry.path,$rollback);$published.Add([pscustomobject]@{path=$entry.path;rollback=$rollback})}}
  $signature=(@($period.key)+@($readStamps)+@($mc.sources|ForEach-Object {File-Signature (Join-Path $DataRoot $_.file)})+@((Get-FileHash -LiteralPath $resolutionPath -Algorithm SHA256).Hash)) -join ';'
  $issues|Export-Csv -LiteralPath (Join-Path $ControlRoot 'Allocation_Sync_Report.csv') -NoTypeInformation -Encoding UTF8
  $newState=[pscustomobject]@{signature=$signature;links=$links};$tmpState=$statePath+'.tmp';$newState|ConvertTo-Json -Depth 12|Set-Content -LiteralPath $tmpState -Encoding UTF8;Move-Item -LiteralPath $tmpState -Destination $statePath -Force
  $pending=@($issues|Where-Object {$_.Result -in @('BLOCKED','REVIEW','CONFLICT','WARNING')}).Count
  return ('Allocation sync: '+$inserted+' new; '+$matched+' linked; '+$pending+' items need review. See Allocation_Sync_Report.csv')
 }catch{
  for($i=$published.Count-1;$i -ge 0;$i--){$t=$published[$i];try{[IO.File]::Copy($t.rollback,$t.path,$true)}catch{Write-Warning ('Rollback failed: '+$t.path)}}
  throw
 }finally{
  if($book){try{$book.Close($false)}catch{}}
  foreach($entry in $books){if($entry.book){try{$entry.book.Close($false)}catch{}}}
  if($app){try{$app.Quit()}catch{};[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
  foreach($stream in $locks){$stream.Dispose()};if($guard){$guard.Dispose()}
  Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
 }
}
