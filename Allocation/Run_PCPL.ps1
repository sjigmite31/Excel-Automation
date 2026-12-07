param([ValidateSet('Office','Master')][string]$Mode='Master',[string]$Owner,[switch]$Once)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $MyInvocation.MyCommand.Path
$config=Get-Content -LiteralPath (Join-Path $root 'config.json') -Raw|ConvertFrom-Json
. (Join-Path $root 'Excel_Helpers.ps1')
# PCPL MOBILE INBOX v1
. (Join-Path $root 'MobileBridge\Apply_Visit_Returns.ps1')
function Write-AllocationLog([string]$m){Write-Host ((Get-Date -Format 'HH:mm:ss')+' '+$m);Add-Content -LiteralPath (Join-Path $root ($Mode+'_'+$Owner+'.log')) -Value ((Get-Date -Format 's')+' '+$m)}
function Put($s,[string]$a,$v){Set-RangeValues $s $a $v}
function GetText($v){if($null -eq $v){return ''};return ([string]$v).Trim()}
function GetPhone($v){$p=(GetText $v)-replace '[^0-9]','';if($p.Length -eq 10){return '91'+$p};if($p.Length -eq 12 -and $p.StartsWith('91')){return $p};return ''}
function Add-PCPLHyperlink($sheet,$anchor,[string]$address,[string]$caption,[string]$tip){
 # Supply a real empty SubAddress string instead of a null COM argument.
 [void]$sheet.Hyperlinks.Add($anchor,$address,'',$tip,$caption)
}
function Get-WhatsAppLauncher([string]$caseId,[string]$url){
 $folder=Join-Path $root 'WhatsApp_Launch';[void](New-Item -ItemType Directory -Path $folder -Force)
 $safeId=$caseId -replace '[^A-Za-z0-9_-]','_';if(-not $safeId){throw 'Case ID is required for the WhatsApp launcher.'}
 $sha=[Security.Cryptography.SHA256]::Create()
 try{$digest=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($url))).Replace('-','').Substring(0,16).ToLowerInvariant()}finally{$sha.Dispose()}
 # Distinct message versions use distinct files so a master refresh cannot
 # overwrite an unsaved back-office message with an older saved version.
 $path=Join-Path $folder ($safeId+'_'+$digest+'.html')
 if($path.Length -gt 240){throw 'Project folder path is too long for the WhatsApp launcher. Use a shorter office folder path.'}
 if(-not [IO.File]::Exists($path)){
  $target=[Net.WebUtility]::HtmlEncode($url)
  $html='<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="refresh" content="0;url='+$target+'"><title>PCPL Visit Details</title></head><body><p><a href="'+$target+'">Open WhatsApp message</a></p><p>Review the case details in WhatsApp, then press Send.</p></body></html>'
  $temporary=$path+'.'+[guid]::NewGuid().ToString('N')+'.tmp'
  try{
   [IO.File]::WriteAllText($temporary,$html,[Text.Encoding]::UTF8)
   try{[IO.File]::Move($temporary,$path)}catch{if(-not [IO.File]::Exists($path)){throw}}
  }finally{if([IO.File]::Exists($temporary)){[IO.File]::Delete($temporary)}}
 }
 return $path
}

function Update-Link($s,[int]$r,$row){
 $cell=$s.Cells.Item($r,18);$cell.Hyperlinks.Delete()
 $phone=GetPhone $row[15];$values=@($row[23],$row[4],$row[5],$row[7],$row[8],$row[3]);$missing=New-Object 'Collections.Generic.List[string]'
 $labels=@('Bank (X)','Customer (E)','Address (F)','Contact person (H)','Contact number (I)','Case type (D)')
 for($i=0;$i -lt 6;$i++){if(-not(GetText $values[$i])){$missing.Add($labels[$i])}}
 if(-not $phone){$missing.Add('valid engineer number (P)')}
 $complete=$missing.Count -eq 0
 if($phone -and $complete){
  $message='Bank Name: '+$values[0]+"`nCustomer Name: "+$values[1]+"`nProperty Address: "+$values[2]+"`nContact Person: "+$values[3]+"`nContact Number: "+$values[4]+"`nType of Case: "+$values[5]
  $url='https://wa.me/'+$phone+'?text='+[Uri]::EscapeDataString($message)
  try{$launcher=Get-WhatsAppLauncher (GetText $row[24]) $url;Add-PCPLHyperlink $s $cell $launcher 'Send WhatsApp' 'Review the message in WhatsApp, then press Send.'}
  catch{Put $s ('R'+$r) 'WhatsApp link error - see helper';Write-AllocationLog ('WhatsApp row '+$r+': '+$_.Exception.Message);throw}
 }else{Put $s ('R'+$r) ('Missing: '+($missing -join ', '))}
 foreach($pair in @(@(22,21),@(23,22))){$c=$s.Cells.Item($r,$pair[0]);$c.Hyperlinks.Delete();$path=GetText $row[$pair[1]];if($path){Add-PCPLHyperlink $s $c $path $path 'Open saved folder'}}
}
function WriteRows($s,$rows){
 $end=1+[int]$config.masterCapacity;$body='A2:AH'+$end
 $s.Range($body).ClearContents()|Out-Null;$s.Range($body).Hyperlinks.Delete()
 if(-not $rows.Count){return};if($rows.Count -gt [int]$config.masterCapacity){throw 'Master capacity exceeded; no records will be truncated.'}
 $m=New-Object 'object[,]' -ArgumentList @($rows.Count,34)
 for($i=0;$i -lt $rows.Count;$i++){for($c=0;$c -lt 34;$c++){$m.SetValue($rows[$i][$c],$i,$c)}}
 $range=$s.Range('A2:AH'+($rows.Count+1));$range.NumberFormat='@';Set-RangeValues $s ('A2:AH'+($rows.Count+1)) $m
 foreach($c in @('J','L','M','U','AA','AB','AE','AF')){$s.Range($c+'2:'+$c+($rows.Count+1)).NumberFormat='dd-mm-yyyy'}
 $s.Range('K2:K'+($rows.Count+1)).NumberFormat='hh:mm'
 # Source WhatsApp and local-folder links are recreated on the consolidated copy.
 for($i=0;$i -lt $rows.Count;$i++){Update-Link $s ($i+2) $rows[$i]}
}
$excel=$null;$book=$null;$reader=$null;$lock=$null;$temp=$null
try{
 $tag=$Mode+'_'+$Owner
 $lock=New-Object IO.FileStream((Join-Path $root ('.'+$tag+'.lock')),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
 $stop=Join-Path $root ('STOP_'+$tag+'.flag');if(Test-Path -LiteralPath $stop){Remove-Item -LiteralPath $stop}
 $backup=Join-Path $root 'Backups';[void](New-Item -ItemType Directory -Path $backup -Force)
 $excel=New-Object -ComObject Excel.Application;$excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.AskToUpdateLinks=$false;$excel.AutomationSecurity=3
 if([double]$excel.Version -lt 14){throw 'Use Windows desktop Excel 2010 or later.'}
 if($Mode -eq 'Office'){
  $source=@($config.sources|Where-Object {$_.owner -eq $Owner});if($source.Count -ne 1){throw 'Unknown back-office name.'}
  $path=Join-Path $root $source[0].file;Copy-Item -LiteralPath $path -Destination (Join-Path $backup ($Owner+'_'+(Get-Date -Format 'yyyyMMdd_HHmmss')+'.xlsx'))
  $book=$excel.Workbooks.Open([string]$path,0,$false);if($book.ReadOnly){throw 'This back-office workbook is already open for editing. Close it, then restart its launcher.'}
  $excel.DisplayAlerts=$true
  $sheet=$book.Worksheets.Item('Allocation')
  $headers=Get-RangeValues $sheet 'A1:AH1'
  for($c=1;$c -le 34;$c++){if([string]$headers.GetValue(1,$c) -cne [string]$config.headers[$c-1]){throw 'Layout does not match config. Run UPDATE_CONTACT_COLUMNS.cmd before starting.'}}
  $seen=@{};$seenNumbers=@{};$links=@{}
  Write-AllocationLog 'Ready. Enter cases in this Excel window. Save with Ctrl+S. Keep this helper open.'
  do{
   try{
    Invoke-PCPLVisitInbox -Book $book -Sheet $sheet -Owner $Owner -AllocationRoot $root
    $raw=Get-RangeValues $sheet 'A2:AH501'
    $people=Get-RangeValues ($book.Worksheets.Item('People')) 'A2:B501';$directory=@{}
    for($p=1;$p -le 500;$p++){$n=GetText $people.GetValue($p,1);if($n){$directory[$n]=GetText $people.GetValue($p,2)}}
    for($i=1;$i -le 500;$i++){
     $r=$i+1;$row=New-Object 'object[]' 34;for($c=0;$c -lt 34;$c++){$row[$c]=$raw.GetValue($i,($c+1))}
     if(-not((GetText $row[1]) -or (GetText $row[2]) -or (GetText $row[4]) -or (GetText $row[5]))){continue}
     $id=GetText $row[24];$isNew=-not $id
     if($isNew){$id=$Owner+'-'+[guid]::NewGuid().ToString('N').Substring(0,12);Put $sheet ('Y'+$r) $id;$row[24]=$id}
     if(-not $row[0]){Put $sheet ('A'+$r) $i}
     if($isNew){if(-not $row[9]){Put $sheet ('J'+$r) ([datetime]::Today.ToOADate())};if($null -eq $row[10] -or $row[10] -eq ''){Put $sheet ('K'+$r) ((Get-Date).TimeOfDay.TotalDays)}}
     if(-not(GetText $row[25])){Put $sheet ('Z'+$r) 'VISIT PENDING'}
     if((GetText $row[33]) -ne $Owner){Put $sheet ('AH'+$r) $Owner}
     $name=GetText $row[14];if($name -ieq 'Bhavesh Naik' -and (GetText $row[15]) -ne '8208728130'){Put $sheet ('P'+$r) '8208728130';$row[15]='8208728130'};$changed=$seen.ContainsKey($id) -and $seen[$id] -ne $name
     if($changed -or ($name -and -not(GetText $row[15]))){
      $num=GetText $row[15];if($directory.ContainsKey($name)){$num=$directory[$name]}elseif($changed -and $num -eq $seenNumbers[$id]){$num=''}
      Put $sheet ('P'+$r) $num;$row[15]=$num
     }
     $seen[$id]=$name;$seenNumbers[$id]=GetText $row[15]
     if((GetText $row[18]) -and -not $row[26]){Put $sheet ('AA'+$r) ([datetime]::Today.ToOADate())}
     if((GetText $row[19]) -and -not $row[27]){Put $sheet ('AB'+$r) ([datetime]::Today.ToOADate())}
     $signature=(@($row[3],$row[4],$row[5],$row[14],$row[15],$row[21],$row[22],$row[23],$row[7],$row[8])|ConvertTo-Json -Compress)
     if(-not $links.ContainsKey($id) -or $links[$id] -ne $signature){Update-Link $sheet $r $row;$links[$id]=$signature}
    }
   }catch{
    if($_.Exception.Message -match '0x800AC472|0x80010001|rejected by callee|busy'){Write-Host 'Finish editing the cell; helper will retry.'}
    else{Write-AllocationLog $_.Exception.Message;try{$null=$book.Name}catch{break}}
   }
   if($Once){break};Start-Sleep -Seconds 1
  }while(-not(Test-Path -LiteralPath $stop))
  # Do not discard or silently save the user's pending edits.
  $excel.DisplayAlerts=$true
  Write-Host 'Helper stopped. Save your workbook and close Excel when finished.'
  $book=$null;$excel=$null
 }else{
  $path=Join-Path $root $config.master;Copy-Item -LiteralPath $path -Destination (Join-Path $backup ('Master_'+(Get-Date -Format 'yyyyMMdd_HHmmss')+'.xlsx'))
  $book=$excel.Workbooks.Open([string]$path,0,$false);if($book.ReadOnly){throw 'Master already open for editing. Close it and restart START_MASTER.cmd.'}
  $reader=New-Object -ComObject Excel.Application;$reader.Visible=$false;$reader.DisplayAlerts=$false;$reader.AutomationSecurity=3;$reader.EnableEvents=$false
  $temp=Join-Path ([IO.Path]::GetTempPath()) ('PCPL_'+[guid]::NewGuid().ToString('N'));[void](New-Item -ItemType Directory -Path $temp)
  # Six offices have 500 rows each. Extend native filter tables on opening the master.
  foreach($sheetName in @('All Cases','Maker Distribution','Checker Distribution','Queries and Holds')){
   $grid=$book.Worksheets.Item($sheetName)
   if($grid.ListObjects.Count -gt 0){[void]$grid.ListObjects.Item(1).Resize($grid.Range('A1:AH'+(1+[int]$config.masterCapacity)))}
  }
  $cache=@{};$all=$book.Worksheets.Item('All Cases');$old=Get-RangeValues $all ('A2:AH'+(1+[int]$config.masterCapacity))
  foreach($source in $config.sources){$cache[$source.owner]=New-Object 'Collections.Generic.List[object]'}
  for($r=1;$r -le [int]$config.masterCapacity;$r++){if($old.GetValue($r,25)){$o=GetText $old.GetValue($r,34);if($cache.ContainsKey($o)){$v=New-Object 'object[]' 34;for($c=0;$c -lt 34;$c++){$v[$c]=$old.GetValue($r,($c+1))};$cache[$o].Add($v)}}}
  # [PCPL master refresh retry v1] Failed cycles leave the last saved master intact.
  $cycle=0;$phase='Starting master';$masterClosed=$false
  Write-AllocationLog '[PCPL master refresh retry v1] Automatic refresh every 60 seconds; failed cycles retry after 10 seconds.'
  do{
   $cycle++;$cycleFailed=$false
   try{
   $phase='Accessing master Sync Status'
   $sync=$book.Worksheets.Item('Sync Status');$i=0
   foreach($source in $config.sources){$i++;$sr=$i+1;$src=$null;$copy=$null
    $phase='Reading saved workbook: '+$source.owner
    try{
     $from=Join-Path $root $source.file;$before=Get-Item -LiteralPath $from;$copy=Join-Path $temp ($source.owner+'_'+$cycle+'.xlsx')
     $stream=New-Object IO.FileStream($from,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
     try{$target=[IO.File]::Create($copy);try{$stream.CopyTo($target)}finally{$target.Dispose()}}finally{$stream.Dispose()}
     $after=Get-Item -LiteralPath $from;if($before.LastWriteTimeUtc -ne $after.LastWriteTimeUtc -or $before.Length -ne $after.Length){throw 'File changed during read; retry on next refresh.'}
     $src=$reader.Workbooks.Open([string]$copy,0,$true);$s=$src.Worksheets.Item('Allocation');$h=Get-RangeValues $s 'A1:AH1'
     for($c=1;$c -le 34;$c++){if([string]$h.GetValue(1,$c) -cne [string]$config.headers[$c-1]){throw 'Column headings changed; restore the supplied headings.'}}
     for($c=1;$c -le 34;$c++){if($s.Cells.Item($s.Rows.Count,$c).End(-4162).Row -gt 501){throw '500-case capacity exceeded. Extend the project before adding more rows.'}}
     $v=Get-RangeValues $s 'A2:AH501';$rows=New-Object 'Collections.Generic.List[object]'
     for($r=1;$r -le 500;$r++){
      if(-not((GetText $v.GetValue($r,2)) -or (GetText $v.GetValue($r,3)) -or (GetText $v.GetValue($r,5)) -or (GetText $v.GetValue($r,6)))){continue}
      if(-not(GetText $v.GetValue($r,25))){throw ('Case ID missing at row '+($r+1)+'. Open with its back-office launcher, then save.')}
      $row=New-Object 'object[]' 34;for($c=0;$c -lt 34;$c++){$row[$c]=$v.GetValue($r,($c+1))};$row[33]=$source.owner;$rows.Add($row)
     }
     $cache[$source.owner]=$rows;Put $sync ('B'+$sr) 'OK';Put $sync ('C'+$sr) $rows.Count;Put $sync ('D'+$sr) ((Get-Date).ToOADate());Put $sync ('E'+$sr) 'Saved workbook read successfully.'
    }catch{Put $sync ('B'+$sr) 'ERROR - data retained';Put $sync ('E'+$sr) $_.Exception.Message;Write-AllocationLog ($source.owner+': '+$_.Exception.Message)}
    finally{
     if($src){try{$src.Close($false)}catch{Write-AllocationLog ('Snapshot close warning for '+$source.owner+': '+$_.Exception.Message)};$src=$null}
     if($copy -and (Test-Path -LiteralPath $copy)){Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue}
    }
   }
   $phase='Combining saved case rows'
   $combined=New-Object 'Collections.Generic.List[object]';$ids=@{};$duplicate=$false
   foreach($source in $config.sources){foreach($row in $cache[$source.owner]){$id=GetText $row[24];if($ids.ContainsKey($id)){$duplicate=$true};$ids[$id]=$true;$combined.Add($row)}}
   if($duplicate){Put $sync 'A10' 'DUPLICATE CASE ID: master data retained. Correct duplicate IDs in source workbooks.'}
   else{
    $makers=New-Object 'Collections.Generic.List[object]';$checkers=New-Object 'Collections.Generic.List[object]';$holds=New-Object 'Collections.Generic.List[object]'
    $phase='Preparing maker, checker and query lists'
    foreach($row in $combined){
     if((GetText $row[25]) -in @('CLOSED','CANCELLED / RETURNED')){continue}
     if((GetText $row[18]) -and -not $row[20]){$makers.Add($row)}
     if((GetText $row[19]) -and -not $row[20]){$checkers.Add($row)}
     if(([string](GetText $row[25])) -like 'HOLD*' -or (GetText $row[29]) -in @('PENDING','IN PROGRESS')){$holds.Add($row)}
    }
    $phase='Updating All Cases';WriteRows $all $combined
    $phase='Updating Maker Distribution';WriteRows ($book.Worksheets.Item('Maker Distribution')) $makers
    $phase='Updating Checker Distribution';WriteRows ($book.Worksheets.Item('Checker Distribution')) $checkers
    $phase='Updating Queries and Holds';WriteRows ($book.Worksheets.Item('Queries and Holds')) $holds
    foreach($name in @('All Cases','Maker Distribution','Checker Distribution','Queries and Holds')){
     $phase='Reapplying filters: '+$name
     $tableSheet=$book.Worksheets.Item($name)
     if($tableSheet.ListObjects.Count -gt 0 -and $tableSheet.FilterMode){[void]$tableSheet.ListObjects.Item(1).AutoFilter.ApplyFilter()}
    }
    Put $sync 'A10' ('Last refresh: '+(Get-Date -Format 'dd-MM-yyyy HH:mm:ss')+'. Saved cases: '+$combined.Count)
   }
   $phase='Calculating and saving master'
   $excel.Calculate();$book.Save()
   Write-AllocationLog ('Master refreshed. Cycle '+$cycle+'. Next check in 60 seconds. Check Sync Status for source errors.')
   }catch{
    $cycleFailed=$true
    $detail='REFRESH RETRY: cycle '+$cycle+'; stage '+$phase+'; '+$_.Exception.Message+'; line '+$_.InvocationInfo.ScriptLineNumber+'; '+$_.InvocationInfo.PositionMessage+'; stack '+$_.ScriptStackTrace
    Write-AllocationLog $detail
    try{$excel.StatusBar='PCPL refresh failed at '+$phase+'. Retrying in 10 seconds; see Master_.log.'}catch{}
    try{if($excel.Workbooks.Count -eq 0){$masterClosed=$true}}catch{
     if($_.Exception.Message -match '0x800706BA|0x80010108|0x800401FD|disconnected|RPC server'){$masterClosed=$true}
    }
    if($Once){throw}
   }
   if($masterClosed){Write-AllocationLog 'Master Excel window was closed. Restart START_MASTER.cmd to resume.';break}
   if($Once){break}
   $delay=60;if($cycleFailed){$delay=10}
   for($wait=0;$wait -lt $delay;$wait++){if(Test-Path -LiteralPath $stop){break};Start-Sleep -Seconds 1}
  }while(-not(Test-Path -LiteralPath $stop))
 }
}catch{Write-AllocationLog ('STOPPED: '+$_.Exception.Message+'; line '+$_.InvocationInfo.ScriptLineNumber+'; '+$_.InvocationInfo.PositionMessage+'; stack '+$_.ScriptStackTrace);Write-Host 'Check the log and close any duplicate Excel windows.';exit 1}
finally{
 if($book){if($Mode -eq 'Office'){try{$excel.DisplayAlerts=$true}catch{};$book=$null;$excel=$null}else{try{$book.Close($false)}catch{}}}
 if($reader){try{$reader.Quit()}catch{}}
 if($excel){try{$excel.Quit()}catch{}}
 if($lock){$lock.Dispose()};if($temp -and (Test-Path -LiteralPath $temp)){Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue}
 [GC]::Collect();[GC]::WaitForPendingFinalizers()
}
