# Monthly storage and carry-forward for the PCPL controller. Windows PowerShell 5.1 compatible.
function Get-MonthInfo([string]$key) {
    $date=[datetime]::MinValue
    if(-not [datetime]::TryParseExact(($key+'-01'),'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$date)){throw 'Invalid MIS month key.'}
    return [pscustomobject]@{key=$key;label=$date.ToString('MMMM yyyy',[Globalization.CultureInfo]::InvariantCulture);folder=('Months/'+$date.ToString('yyyy-MM_MMMM',[Globalization.CultureInfo]::InvariantCulture));master=('Master_MIS_'+$date.ToString('MMMM_yyyy',[Globalization.CultureInfo]::InvariantCulture)+'.xlsx');end=$date.AddMonths(1).AddDays(-1)}
}
function Write-JsonAtomic([string]$path,$value) {
    $temporary=$path+'.'+[guid]::NewGuid().ToString('N')+'.tmp'
    try {
        $json=$value|ConvertTo-Json -Depth 12
        [IO.File]::WriteAllText($temporary,$json,(New-Object Text.UTF8Encoding($false)))
        if(Test-Path -LiteralPath $path){[IO.File]::Replace($temporary,$path,($path+'.previous'))}
        else{[IO.File]::Move($temporary,$path)}
    }finally{if(Test-Path -LiteralPath $temporary){Remove-Item -LiteralPath $temporary -Force}}
}
function Resolve-MonthFolder($period) {
    if([IO.Path]::IsPathRooted([string]$period.folder)){throw 'Month folder must be relative to the MIS program folder.'}
    $base=[IO.Path]::GetFullPath($controlRoot).TrimEnd([IO.Path]::DirectorySeparatorChar)
    $path=[IO.Path]::GetFullPath((Join-Path $base ([string]$period.folder)))
    if($path -ne $base -and -not $path.StartsWith(($base+[IO.Path]::DirectorySeparatorChar),[StringComparison]::OrdinalIgnoreCase)){throw 'Month folder is outside the MIS folder.'}
    if([IO.Path]::GetFileName([string]$period.master) -ne [string]$period.master){throw 'Invalid monthly Master filename.'}
    return $path
}
function Write-CurrentMonthNotice($period) {
    $info=Get-MonthInfo $period.key
    $lines=@('PCPL MIS - '+$info.label,'Active folder: '+(Resolve-MonthFolder $period),'Master: '+$period.master,'Use OPEN_BACKOFFICE.cmd to open your current-month file.','Previous monthly reports are in History. Do not enter new data in old-month files.')
    $lines|Set-Content -LiteralPath (Join-Path $controlRoot 'CURRENT_MONTH.txt') -Encoding UTF8
}
function Assert-ReadyFolder([string]$path,[string]$transaction) {
    $marker=Join-Path $path 'MONTH_READY.json'
    if(-not(Test-Path -LiteralPath $marker)){throw ('Existing monthly folder has no completion marker: '+$path)}
    $ready=Get-Content -LiteralPath $marker -Raw|ConvertFrom-Json
    if($ready.transaction -ne $transaction){throw ('A different monthly folder already exists. No overwrite was made: '+$path)}
}
function Complete-MonthTransition($journal,[switch]$SourcesLocked) {
    $statePath=Join-Path $controlRoot 'Month_State.json'
    $current=Get-Content -LiteralPath $statePath -Raw|ConvertFrom-Json
    if($current.key -ne $journal.previous.key -and $current.key -ne $journal.next.key){throw 'Monthly transition state conflicts with the active month.'}
    # Recover an interrupted publish only if its original source bytes are unchanged.
    if(-not $SourcesLocked -and $current.key -ne $journal.next.key){
        $oldRoot=Resolve-MonthFolder $journal.previous
        foreach($source in $journal.fingerprints){
            $hash=(Get-FileHash -LiteralPath (Join-Path $oldRoot $source.file) -Algorithm SHA256).Hash
            if($hash -ne $source.hash){throw 'A monthly switch was interrupted and old-month source data has since changed. All copies were retained. Send Refresh.log before continuing the switch.'}
        }
    }
    foreach($entry in @($journal.archive,$journal.active)){
        $targetPeriod=[pscustomobject]@{folder=$entry.target;master='check.xlsx'}
        $stagePeriod=[pscustomobject]@{folder=$entry.stage;master='check.xlsx'}
        $target=Resolve-MonthFolder $targetPeriod;$stage=Resolve-MonthFolder $stagePeriod
        if(Test-Path -LiteralPath $target){Assert-ReadyFolder $target $journal.transaction}
        else{
            Assert-ReadyFolder $stage $journal.transaction
            $parent=Split-Path -Parent $target
            if(-not(Test-Path -LiteralPath $parent)){[void](New-Item -ItemType Directory -Path $parent)}
            [IO.Directory]::Move($stage,$target)
        }
    }
    if($current.key -ne $journal.next.key){Write-JsonAtomic $statePath $journal.next}
    Write-CurrentMonthNotice $journal.next
    Remove-Item -LiteralPath (Join-Path $controlRoot 'Month_Transition.json') -Force
    # Remove only the now-empty staging parent, never an archive or active month.
    $parent=Split-Path -Parent (Join-Path $controlRoot $journal.active.stage)
    if((Test-Path -LiteralPath $parent) -and @(Get-ChildItem -LiteralPath $parent -Force).Count -eq 0){Remove-Item -LiteralPath $parent -Force -ErrorAction SilentlyContinue}
    return $journal.next
}
function Initialize-MonthState($baseConfig) {
    $path=Join-Path $controlRoot 'Month_State.json'
    if(-not(Test-Path -LiteralPath $path)){
        $initial=[pscustomobject]@{version=1;key=(Get-Date -Format 'yyyy-MM');folder='.';master=[string]$baseConfig.master;carryCount=0}
        Write-JsonAtomic $path $initial
    }
    $journalPath=Join-Path $controlRoot 'Month_Transition.json'
    if(Test-Path -LiteralPath $journalPath){
        Write-Log 'Recovering a fully prepared monthly switch.'
        $journal=Get-Content -LiteralPath $journalPath -Raw|ConvertFrom-Json
        return Complete-MonthTransition $journal
    }
    $period=Get-Content -LiteralPath $path -Raw|ConvertFrom-Json
    $null=Get-MonthInfo $period.key
    $null=Resolve-MonthFolder $period
    Write-CurrentMonthNotice $period
    return $period
}
function Get-RecordedDay($value,[string]$field) {
    if($null -eq $value){return $null}
    if($value -is [string]){
        if([string]::IsNullOrWhiteSpace($value) -or $value.Trim().ToUpperInvariant() -in @('NA','N/A')){return $null}
        $value=Convert-InputDate $value
    }
    if($value -is [datetime]){return [math]::Floor($value.ToOADate())}
    if($value -is [ValueType] -and $value -isnot [bool]){
        $number=[Convert]::ToDouble($value,[Globalization.CultureInfo]::InvariantCulture)
        if($number -ge 1 -and $number -lt 2958466){return [math]::Floor($number)}
    }
    throw ('Invalid '+$field+' date. Correct it before monthly carry-forward.')
}
function Get-CarryForwardSnapshot($snapshot,[int]$capacity,[datetime]$cutoff) {
    $result=@();$previous=@();$total=0;$carriedTotal=0;$counts=@()
    $done=@('VISIT DONE','REPORT IS IN PROCESS','REPORT IN PROGRESS','REPORT IN CHECKING','REPORT FOR SIGN','REPORT SUBMITTED','REPORT SENT','CANCELLED / RETURNED','CANCELED / RETURNED','CANCELLED','CANCELED','RETURNED')
    $pending=@('','VISIT PENDING','VISIT FOR TOMORROW','VISIT ISSUE','HOLD FOR QUERY OR DOCUMENTS')
    foreach($item in $snapshot.snapshots){
        $left=New-Object 'object[,]' -ArgumentList @(($capacity-1),13)
        $right=New-Object 'object[,]' -ArgumentList @(($capacity-1),7)
        $previousLeft=New-Object 'object[,]' -ArgumentList @(($capacity-1),13)
        $previousRight=New-Object 'object[,]' -ArgumentList @(($capacity-1),7)
        $extra=New-Object 'object[,]' -ArgumentList @(($capacity-1),22)
        $previousExtra=New-Object 'object[,]' -ArgumentList @(($capacity-1),22)
        $outRow=0;$oldCount=0;$bankCarried=0;$newEntered=0
        for($r=0;$r -lt ($capacity-1);$r++){
            $ref=[string]($item.left.GetValue($r,0))
            if([string]::IsNullOrWhiteSpace($ref)){
                # A populated input row without a reference must not disappear on rollover.
                for($c=0;$c -lt 13;$c++){if(-not [string]::IsNullOrWhiteSpace([string]($item.left.GetValue($r,$c)))){throw ($item.name+' row '+($r+2)+': Ref No. missing; monthly switch postponed.')}}
                for($c=0;$c -lt 7;$c++){if(-not [string]::IsNullOrWhiteSpace([string]($item.right.GetValue($r,$c)))){throw ($item.name+' row '+($r+2)+': Ref No. missing; monthly switch postponed.')}}
                continue
            }
            $received=Get-RecordedDay ($item.left.GetValue($r,6)) ($item.name+' / '+$ref+' document received')
            # New-month entries saved before the switch belong to the new month, even if visited.
            $isNew=$null -ne $received -and $received -gt [math]::Floor($cutoff.ToOADate())
            if(-not $isNew){
                for($c=0;$c -lt 13;$c++){$previousLeft.SetValue(($item.left.GetValue($r,$c)),$oldCount,$c)}
                for($c=0;$c -lt 7;$c++){$previousRight.SetValue(($item.right.GetValue($r,$c)),$oldCount,$c)}
                for($c=0;$c -lt 22;$c++){$previousExtra.SetValue(($item.extra.GetValue($r+1,$c+1)),$oldCount,$c)}
                $oldCount++
            }
            $status=([string]($item.left.GetValue($r,12))).Trim().ToUpperInvariant() -replace '\s+',' '
            if(-not $isNew -and $status -in $done){continue}
            if(-not $isNew -and $status -notin $pending){throw ($item.name+' / '+$ref+': unrecognised Case Status '+$status+'. Correct it before monthly carry-forward.')}
            $visit=Get-RecordedDay ($item.left.GetValue($r,10)) ($item.name+' / '+$ref+' visit')
            $submitted=Get-RecordedDay ($item.left.GetValue($r,11)) ($item.name+' / '+$ref+' submission')
            # A future visit date is a schedule, not evidence that the visit is complete.
            if(-not $isNew -and ($null -ne $submitted -or ($null -ne $visit -and $visit -le [math]::Floor($cutoff.ToOADate())))){continue}
            for($c=0;$c -lt 13;$c++){$left.SetValue(($item.left.GetValue($r,$c)),$outRow,$c)}
            for($c=0;$c -lt 7;$c++){$right.SetValue(($item.right.GetValue($r,$c)),$outRow,$c)}
            for($c=0;$c -lt 22;$c++){$extra.SetValue(($item.extra.GetValue($r+1,$c+1)),$outRow,$c)}
            $outRow++;$total++
            if($isNew){$newEntered++}else{$bankCarried++;$carriedTotal++}
        }
        $result+=@{name=$item.name;left=$left;right=$right;extra=$extra}
        $previous+=@{name=$item.name;left=$previousLeft;right=$previousRight;extra=$previousExtra}
        $counts+=[pscustomobject]@{bank=$item.name;previousCases=$oldCount;carried=$bankCarried;nextMonthAlreadyEntered=$newEntered;leftInPreviousMonth=($oldCount-$bankCarried)}
    }
    return @{snapshots=$result;previousSnapshots=$previous;cases=$total;carried=$carriedTotal;counts=$counts}
}
function Set-MonthLabels($book,$period) {
    $info=Get-MonthInfo $period.key
    foreach($pair in @(@('TAT Summary','B2',($info.label+' - TAT Summary')),@('Bank TAT Charts','B2',($info.label+' - Bank-wise TAT')),@('Sync Status','A2',('PCPL MIS - '+$info.label)))){
        $sheet=$null
        try{$sheet=$book.Worksheets.Item($pair[0]);Set-RangeValues $sheet $pair[1] $pair[2]}
        finally{Release-Com $sheet}
    }
    $sheet=$null
    try{
        $sheet=$book.Worksheets.Item('Abstract')
        Set-RangeValues $sheet 'N1' 'MIS Month'
        Set-RangeValues $sheet 'N2' $info.label
    }finally{Release-Com $sheet}
    $sheet=$null
    try{
        $sheet=$book.Worksheets.Item('Sync Status')
        Set-RangeValues $sheet 'A3' ($info.label+'; opening carry-forward: '+$period.carryCount+' unvisited cases. Original dates retained.')
    }finally{Release-Com $sheet}
}
function Freeze-ArchiveClock($book,[datetime]$cutoff,[int]$bankCount) {
    $sheet=$null
    try{
        $sheet=$book.Worksheets.Item('Abstract')
        $address='E2:E'+($bankCount+1)
        $formulas=Get-RangeValues $sheet $address 'Formula'
        if($formulas -is [Array]){
            $dateFormula='DATE('+$cutoff.Year+','+$cutoff.Month+','+$cutoff.Day+')'
            for($r=$formulas.GetLowerBound(0);$r -le $formulas.GetUpperBound(0);$r++){
                $f=$formulas.GetValue($r,$formulas.GetLowerBound(1))
                if($f -is [string]){$formulas.SetValue(($f.Replace('TODAY()',$dateFormula)),$r,$formulas.GetLowerBound(1))}
            }
            Set-RangeValues $sheet $address $formulas 'Formula'
        }
    }finally{Release-Com $sheet}
}
function Write-BankSnapshots($book,$snapshots,[int]$capacity) {
    foreach($item in $snapshots){
        $sheet=$null
        try{
            $sheet=$book.Worksheets.Item([string]$item.name)
            Set-RangeValues $sheet ("A2:M$capacity") $item.left
            Set-RangeValues $sheet ("O2:U$capacity") $item.right
            Set-RangeValues $sheet ("W2:AR$capacity") $item.extra
        }finally{Release-Com $sheet}
    }
}
function Save-MonthWorkbook($book) {
    try{
        $reader.Calculate()
        # Save editable files in Automatic mode so staff formulas update in Excel 2003/2010.
        $reader.Calculation=-4105
        $book.Save()
    }finally{$reader.Calculation=-4135}
}
function Invoke-MonthRollover($period,$baseConfig,[int]$capacity) {
    $todayKey=Get-Date -Format 'yyyy-MM'
    if($period.key -eq $todayKey){return $period}
    $oldInfo=Get-MonthInfo $period.key;$newInfo=Get-MonthInfo ($oldInfo.end.AddDays(1).ToString('yyyy-MM'))
    if($oldInfo.key -gt $newInfo.key){throw 'The PC date is before the active MIS month. Check the Windows date; no backwards rollover is allowed.'}
    $journalPath=Join-Path $controlRoot 'Month_Transition.json'
    if(Test-Path -LiteralPath $journalPath){
        $journal=Get-Content -LiteralPath $journalPath -Raw|ConvertFrom-Json
        return Complete-MonthTransition $journal
    }
    Write-Log ('Monthly switch: '+$oldInfo.label+' -> '+$newInfo.label+'. All back-office files must be saved and closed.')
    $transaction=[guid]::NewGuid().ToString('N')
    $stageRel='.monthly_stage_'+$transaction
    $archiveRel='History/'+$oldInfo.end.ToString('yyyy-MM_MMMM',[Globalization.CultureInfo]::InvariantCulture)
    if(Test-Path -LiteralPath (Join-Path $controlRoot $archiveRel)){throw 'The previous-month archive already exists. No files were overwritten. Send Refresh.log.'}
    if(Test-Path -LiteralPath (Join-Path $controlRoot $newInfo.folder)){throw 'The next-month folder already exists. No files were overwritten. Send Refresh.log.'}
    $stage=Join-Path $controlRoot $stageRel
    $archive=Join-Path $stage 'archive';$active=Join-Path $stage 'active'
    $handles=@();$fingerprints=@();$carry=@();$staged=$false
    $oldRoot=$script:root;$oldState=$script:state;$oldCalculation=$excel.Calculation
    try{
        # No copies are published while an operator can still save the old source files.
        foreach($source in $baseConfig.sources){
            try{$stream=New-Object IO.FileStream((Join-Path $oldRoot $source.file),[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::None)}
            catch{throw ('Save and close '+$source.owner+' back-office file on all PCs. Monthly switch will retry automatically. '+$_.Exception.Message)}
            $handles+=@{source=$source;stream=$stream}
        }
        [void](New-Item -ItemType Directory -Path (Join-Path $archive 'BackOffice') -Force)
        [void](New-Item -ItemType Directory -Path (Join-Path $active 'BackOffice') -Force)
        foreach($entry in $handles){
            $copy=Join-Path $archive $entry.source.file
            $out=$null
            try{$out=New-Object IO.FileStream($copy,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None);$entry.stream.CopyTo($out)}
            finally{if($out){$out.Dispose()}}
            $fingerprints+=[pscustomobject]@{file=[string]$entry.source.file;hash=(Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash}
        }
        $excel.Calculation=-4135
        # Re-read the locked snapshots, including any saves since the last normal refresh.
        $script:root=$archive;$script:state=@{}
        foreach($source in $baseConfig.sources){
            $snapshot=Read-Snapshot $source $capacity
            $next=Get-CarryForwardSnapshot $snapshot $capacity $oldInfo.end
            Apply-Snapshot @{snapshots=$next.previousSnapshots} $capacity
            $carry+=@{source=$source;snapshot=$next;newFile=('BackOffice/'+$source.owner+'_MIS_'+$newInfo.end.ToString('MMMM_yyyy',[Globalization.CultureInfo]::InvariantCulture)+[IO.Path]::GetExtension([string]$source.file))}
        }
        $script:root=$oldRoot;$script:state=$oldState
        Set-MonthLabels $master $period
        $summary=$master.Worksheets.Item('Sync Status')
        try{
            foreach($entry in $carry){
                $r=[int]$entry.source.statusRow;$previousCount=0
                foreach($bank in $entry.snapshot.counts){$previousCount+=$bank.previousCases}
                Set-RangeValues $summary ("E$r") 'Month closed'
                Set-RangeValues $summary ("F$r") $previousCount
                Set-RangeValues $summary ("G$r") ('Final saved inputs for '+$oldInfo.label)
            }
        }finally{Release-Com $summary}
        $excel.Calculate();$excel.Calculation=$oldCalculation;$master.Save()
        $archiveMaster=Join-Path $archive $oldInfo.master
        $master.SaveCopyAs($archiveMaster)
        $newMaster=Join-Path $active $newInfo.master
        $master.SaveCopyAs($newMaster)
        $carryCount=0;$openingCaseCount=0;$audit=@()
        foreach($entry in $carry){
            $source=$entry.source;$carryCount+=$entry.snapshot.carried;$openingCaseCount+=$entry.snapshot.cases
            foreach($count in $entry.snapshot.counts){$audit+=[pscustomobject]@{owner=$source.owner;bank=$count.bank;previousCases=$count.previousCases;carried=$count.carried;leftInPreviousMonth=$count.leftInPreviousMonth;nextMonthAlreadyEntered=$count.nextMonthAlreadyEntered}}
            $sourceOld=Join-Path $archive $source.file;$sourceNew=Join-Path $active $entry.newFile
            [IO.File]::Copy($sourceOld,$sourceNew,$false)
            $book=$null
            try{
                $book=$reader.Workbooks.Open($sourceNew,0,$false)
                if($book.ReadOnly){throw 'Staged monthly source unexpectedly opened read-only.'}
                Write-BankSnapshots $book $entry.snapshot.snapshots $capacity
                # Keep back-office summaries/calculated columns and chart caches current before saving.
                Save-MonthWorkbook $book
            }finally{if($book){$book.Close($false);Release-Com $book}}
            $book=$null
            try{
                $book=$reader.Workbooks.Open($sourceOld,0,$false)
                Write-BankSnapshots $book $entry.snapshot.previousSnapshots $capacity
                Freeze-ArchiveClock $book $oldInfo.end (@($source.sheets).Count)
                Save-MonthWorkbook $book
            }finally{if($book){$book.Close($false);Release-Com $book}}
        }
        $nextPeriod=[pscustomobject]@{version=1;key=$newInfo.key;folder=$newInfo.folder;master=$newInfo.master;carryCount=$carryCount}
        $book=$null
        try{
            $book=$reader.Workbooks.Open($newMaster,0,$false)
            foreach($entry in $carry){Write-BankSnapshots $book $entry.snapshot.snapshots $capacity}
            Set-MonthLabels $book $nextPeriod
            $sheet=$book.Worksheets.Item('Sync Status')
            try{
                Set-RangeValues $sheet 'B5' 'New month; awaiting first refresh'
                Set-RangeValues $sheet 'B6' 'Not started'
                foreach($entry in $carry){
                    $r=[int]$entry.source.statusRow
                    Set-RangeValues $sheet ("C$r") $null;Set-RangeValues $sheet ("D$r") $null
                    Set-RangeValues $sheet ("E$r") 'Opening cases';Set-RangeValues $sheet ("F$r") $entry.snapshot.cases
                    Set-RangeValues $sheet ("G$r") ($entry.snapshot.carried.ToString()+' unvisited cases from '+$oldInfo.label+'; total opening cases '+$entry.snapshot.cases)
                }
            }finally{Release-Com $sheet}
            Save-MonthWorkbook $book
        }finally{if($book){$book.Close($false);Release-Com $book}}
        $book=$null
        try{
            $book=$reader.Workbooks.Open($archiveMaster,0,$false)
            Freeze-ArchiveClock $book $oldInfo.end ([int]$baseConfig.masterBankCount)
            Save-MonthWorkbook $book
        }finally{if($book){$book.Close($false);Release-Com $book}}
        $nextConfig=$baseConfig|ConvertTo-Json -Depth 12|ConvertFrom-Json
        $nextConfig.master=$newInfo.master;$nextConfig.initialCaseCount=$openingCaseCount
        foreach($entry in $carry){foreach($source in $nextConfig.sources){if($source.owner -eq $entry.source.owner){$source.file=$entry.newFile}}}
        Write-JsonAtomic (Join-Path $active 'config.json') $nextConfig
        $oldConfig=$baseConfig|ConvertTo-Json -Depth 12|ConvertFrom-Json
        $oldConfig.master=$oldInfo.master
        Write-JsonAtomic (Join-Path $archive 'config.json') $oldConfig
        $audit|Export-Csv -LiteralPath (Join-Path $active 'Carry_Forward.csv') -NoTypeInformation -Encoding UTF8
        $audit|Export-Csv -LiteralPath (Join-Path $archive 'Carry_Forward.csv') -NoTypeInformation -Encoding UTF8
        $marker=[pscustomobject]@{transaction=$transaction;previous=$period.key;next=$nextPeriod.key;created=(Get-Date -Format 's');carried=$carryCount}
        Write-JsonAtomic (Join-Path $archive 'MONTH_READY.json') $marker
        Write-JsonAtomic (Join-Path $active 'MONTH_READY.json') $marker
        $journal=[pscustomobject]@{transaction=$transaction;previous=$period;next=$nextPeriod;fingerprints=$fingerprints;archive=[pscustomobject]@{stage=($stageRel+'/archive');target=$archiveRel};active=[pscustomobject]@{stage=($stageRel+'/active');target=$newInfo.folder}}
        Write-JsonAtomic $journalPath $journal
        $staged=$true
        $committed=Complete-MonthTransition $journal -SourcesLocked
        Write-Log ('New month ready: '+$newInfo.label+'; '+$carryCount+' unvisited cases carried. Use OPEN_BACKOFFICE.cmd for the new files.')
        return $committed
    }finally{
        $script:root=$oldRoot;$script:state=$oldState
        try{$excel.Calculation=$oldCalculation}catch{}
        foreach($entry in $handles){$entry.stream.Dispose()}
        # Unpublished attempts may be retried. A ready transaction is retained for recovery.
        if(-not $staged -and (Test-Path -LiteralPath $stage)){Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue}
    }
}
