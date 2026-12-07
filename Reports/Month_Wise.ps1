param([switch]$Once,[switch]$Open)
# Mumbai HO monthly reports. Never opens an office data file for writing.
$ErrorActionPreference='Stop'
$base=Split-Path -Parent $MyInvocation.MyCommand.Path
$inv=[Globalization.CultureInfo]::InvariantCulture
function Log([string]$text){$line=(Get-Date -Format 'dd-MM-yyyy HH:mm:ss')+' '+$text;Write-Host $line;Add-Content -LiteralPath (Join-Path $base 'Month_Wise.log') -Value $line}
function ReadJson([string]$p){return (Get-Content -LiteralPath $p -Raw|ConvertFrom-Json)}
function Release($o){if($null -ne $o -and [Runtime.InteropServices.Marshal]::IsComObject($o)){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($o)}}
function ReadCells($s,[string]$address){$r=$s.Range($address);try{$v=$r.Value2;return ,$v}finally{Release $r}}
function WriteCells($s,[string]$address,$v){$r=$s.Range($address);try{$r.Value2=$v}finally{Release $r}}
function Day($v){
 if($null -eq $v -or [string]::IsNullOrWhiteSpace([string]$v)){return $null}
 if($v -is [datetime]){return $v.Date}
 if($v -is [ValueType] -and $v -isnot [bool]){try{return [datetime]::FromOADate([double]$v).Date}catch{return $null}}
 $d=[datetime]::MinValue
 foreach($f in @('dd-MM-yyyy','d-M-yyyy','dd/MM/yyyy','d/M/yyyy','yyyy-MM-dd','dd.MM.yyyy','d.M.yyyy','dd-MMM-yyyy','d-MMM-yyyy','dd-MM-yyyy HH:mm:ss','dd/MM/yyyy HH:mm:ss','yyyy-MM-ddTHH:mm:ss')){
  if([datetime]::TryParseExact(([string]$v).Trim(),$f,$inv,[Globalization.DateTimeStyles]::None,[ref]$d)){return $d.Date}
 }
 return $null
}
function Text($v){if($null -eq $v){return ''};return ([string]$v).Trim()}
function Present($row,[string]$kind){
 if($kind -eq 'Allocation'){return ((Text $row[1]) -or (Text $row[2]) -or (Text $row[4]) -or (Text $row[5]))}
 return ((Text $row[0]) -or (Text $row[1]) -or (Text $row[3]) -or (Text $row[4]))
}
function CaseMonth($row,[string]$kind){
 $date=$null
 if($kind -eq 'Allocation'){$date=Day $row[9];if($null -eq $date){$date=Day $row[11]}}
 else{$date=Day $row[7];if($null -eq $date){$date=Day $row[6]}}
 if($null -eq $date){return 'Undated'}
 return $date.ToString('yyyy-MM')
}
function PendingVisit($row,[string]$kind){
 if($kind -eq 'Allocation'){$status=(Text $row[25]).ToUpperInvariant();$visit=Day $row[12];$submitted=Day $row[20]}
 else{$status=(Text $row[12]).ToUpperInvariant();$visit=Day $row[10];$submitted=Day $row[11]}
 if($null -ne $submitted){return $false}
 if($status -in @('VISIT DONE','REPORT IS IN PROCESS','REPORT IN PROCESS','REPORT IN PROGRESS','REPORT IN CHECKING','REPORT FOR SIGN','REPORT SUBMITTED','REPORT SENT','CLOSED','CANCELLED / RETURNED','CANCELED / RETURNED','CANCELLED','CANCELED','RETURNED')){return $false}
 if($null -ne $visit -and $visit -le [datetime]::Today){return $false}
 return ($status -eq '' -or $status -in @('VISIT PENDING','VISIT FOR TOMORROW','VISIT SCHEDULED','VISIT ISSUE') -or $status.StartsWith('HOLD'))
}
function FolderName([string]$key){if($key -eq 'Undated'){return 'Undated'};return ([datetime]::ParseExact(($key+'-01'),'yyyy-MM-dd',$inv)).ToString('yyyy-MM_MMMM',$inv)}
function ReadRows($sheet,[int]$cap,[int]$width,[string]$kind){
 $last=if($width -eq 34){'AH'}else{'AR'}
 $data=ReadCells $sheet ('A2:'+$last+($cap+1));$rows=New-Object 'Collections.Generic.List[object]'
 for($r=1;$r -le $cap;$r++){$row=New-Object 'object[]' $width;for($c=0;$c -lt $width;$c++){$row[$c]=$data.GetValue($r,($c+1))};if(Present $row $kind){$rows.Add($row)}}
 # Refuse to omit populated data beyond configured capacity.
 foreach($c in $(if($kind -eq 'Allocation'){@(2,3,5,6)}else{@(1,2,4,5)})){
  $cell=$sheet.Cells.Item($sheet.Rows.Count,$c);$end=$cell.End(-4162)
  try{if([int]$end.Row -gt ($cap+1)){throw ('Populated rows exceed configured capacity on '+$sheet.Name+'. Increase capacity before exporting.')}}finally{Release $end;Release $cell}
 }
 return ,$rows
}
function WriteRows($s,$rows,[int]$capacity,[string]$kind){
 $width=if($kind -eq 'Allocation'){34}else{44};if($rows.Count -gt $capacity){throw 'Monthly capacity exceeded. No output published.'}
 $last=if($width -eq 34){'AH'}else{'AR'}
 if($kind -eq 'Allocation'){$rng=$s.Range('A2:AH'+($capacity+1));try{[void]$rng.ClearContents();[void]$rng.Hyperlinks.Delete()}finally{Release $rng}}
 else{foreach($a in @(('A2:M'+($capacity+1)),('O2:U'+($capacity+1)),('W2:AR'+($capacity+1)))){$rng=$s.Range($a);try{[void]$rng.ClearContents()}finally{Release $rng}}}
 if($rows.Count -eq 0){return}
 $segments=New-Object 'Collections.Generic.List[object]'
 if($kind -eq 'Allocation'){$segments.Add(@(0,33,'A','AH'))}else{$segments.Add(@(0,12,'A','M'));$segments.Add(@(14,20,'O','U'));$segments.Add(@(22,43,'W','AR'))}
 foreach($segment in $segments){
  $start=[int]$segment[0];$finish=[int]$segment[1];$matrix=New-Object 'object[,]' -ArgumentList @($rows.Count,($finish-$start+1))
  for($r=0;$r -lt $rows.Count;$r++){for($c=$start;$c -le $finish;$c++){$value=$rows[$r][$c];if($value -is [string] -and $value.StartsWith('=')){$value="'"+$value};$matrix.SetValue($value,$r,($c-$start))}}
  WriteCells $s ($segment[2]+'2:'+ $segment[3]+($rows.Count+1)) $matrix
 }
 if($kind -eq 'Allocation'){
  foreach($col in @('J','L','M','U','AA','AB','AE','AF')){$rng=$s.Range($col+'2:'+$col+($capacity+1));try{$rng.NumberFormat='dd-mm-yyyy'}finally{Release $rng}}
  $rng=$s.Range('K2:K'+($capacity+1));try{$rng.NumberFormat='hh:mm'}finally{Release $rng}
  # Monthly exports are reports. Keep original folder links usable; WhatsApp is used in the live workbook.
  for($r=0;$r -lt $rows.Count;$r++){foreach($col in @(22,23)){$address=Text $rows[$r][$col-1];if($address){$anchor=$s.Cells.Item(($r+2),$col);try{[void]$s.Hyperlinks.Add($anchor,$address,'','Open folder',$address)}finally{Release $anchor}}};$s.Cells.Item(($r+2),18).Value2='Use live Allocation'}
 }
}
function InfoSheet($book,[string]$key,[string]$kind,[int]$count,[int]$carry,[int]$undated){
 $s=$null
 try{$s=$book.Worksheets.Item('Month Details')}catch{$s=$book.Worksheets.Add();$s.Name='Month Details'}
 try{
  [void]$s.Cells.ClearContents()
  $m=New-Object 'object[,]' -ArgumentList @(9,2)
  $pairs=@(@('PCPL Mumbai HO',($kind+' monthly report')),@('Month',$key),@('Generated',(Get-Date -Format 'dd-MM-yyyy HH:mm:ss')),@('Cases received in this month',$count),@('Opening pending visits',$carry),@('Undated cases in source',$undated),@('Month rule','Initiation date; document received date used if initiation is missing/invalid.'),@('Data entry','Continue using the existing live back-office launcher. Monthly files are report copies.'),@('History','Past reports show latest saved status. They do not reconstruct historical status.'))
  for($i=0;$i -lt 9;$i++){$m.SetValue($pairs[$i][0],$i,0);$m.SetValue($pairs[$i][1],$i,1)}
  WriteCells $s 'A1:B9' $m;$s.Columns.Item(1).ColumnWidth=31;$s.Columns.Item(2).ColumnWidth=95;$s.Range('A1:B9').WrapText=$true;$s.Range('A1:B1').Font.Bold=$true;$s.Range('A1:B9').Rows.AutoFit()|Out-Null
 }finally{Release $s}
}
function Publish($book,[string]$target){
 $dir=Split-Path -Parent $target;[void](New-Item -ItemType Directory -Path $dir -Force)
 $tmp=Join-Path $dir ('.building_'+[guid]::NewGuid().ToString('N')+'.xlsx')
 try{
  $book.CheckCompatibility=$false;$book.SaveAs($tmp,51);$book.Close($false);Release $book
  if(Test-Path -LiteralPath $target){[IO.File]::Replace($tmp,$target,$null)}else{[IO.File]::Move($tmp,$target)}
 }finally{if(Test-Path -LiteralPath $tmp){Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue}}
}
function Snapshot([string]$path,[string]$dest){
 $before=Get-Item -LiteralPath $path
 $inputStream=New-Object IO.FileStream($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
 try{$output=[IO.File]::Create($dest);try{$inputStream.CopyTo($output)}finally{$output.Dispose()}}finally{$inputStream.Dispose()}
 $after=Get-Item -LiteralPath $path
 if($before.Length -ne $after.Length -or $before.LastWriteTimeUtc -ne $after.LastWriteTimeUtc){throw 'Source changed while being read. Retrying next cycle.'}
}
function MakeAllocation($app,$settings,[string]$temp){
 $root=[string]$settings.allocationFolder;$config=ReadJson (Join-Path $root 'config.json');$groups=@{};$keys=@{};$all=New-Object 'Collections.Generic.List[object]'
 foreach($source in $config.sources){
  $copy=Join-Path $temp ([IO.Path]::GetFileName([string]$source.file));Snapshot (Join-Path $root $source.file) $copy
  $book=$null;$s=$null
  try{
   $book=$app.Workbooks.Open($copy,0,$true);$s=$book.Worksheets.Item('Allocation');$h=ReadCells $s 'A1:AH1'
   for($c=1;$c -le 34;$c++){if([string]$h.GetValue(1,$c) -cne [string]$config.headers[$c-1]){throw ('Changed column headings: '+$source.owner)}}
   $rows=ReadRows $s ([int]$config.capacity) 34 'Allocation'
   foreach($row in $rows){$row[33]=[string]$source.owner;$all.Add($row);$keys[(CaseMonth $row 'Allocation')]=$true}
   $groups[[string]$source.owner]=@{rows=$rows;copy=$copy}
  }finally{Release $s;if($book){$book.Close($false);Release $book}}
 }
 $current=Get-Date -Format 'yyyy-MM';$keys[$current]=$true;$undated=@($all|Where-Object {(CaseMonth $_ 'Allocation') -eq 'Undated'}).Count
 $template=Join-Path $temp 'Allocation_Master.xlsx';Snapshot (Join-Path $root $config.master) $template
 foreach($key in @($keys.Keys|Sort-Object)){
  $own=New-Object 'Collections.Generic.List[object]';$carry=New-Object 'Collections.Generic.List[object]'
  foreach($row in $all){$month=CaseMonth $row 'Allocation';if($month -eq $key){$own.Add($row)}elseif($key -eq $current -and $month -ne 'Undated' -and $month -lt $current -and (PendingVisit $row 'Allocation')){$carry.Add($row)}}
  $combined=New-Object 'Collections.Generic.List[object]';foreach($row in $own){$combined.Add($row)};foreach($row in $carry){$combined.Add($row)}
  $book=$null
  try{
   $book=$app.Workbooks.Open($template,0,$false)
   foreach($name in @('All Cases','Maker Distribution','Checker Distribution','Queries and Holds')){
    $rows=New-Object 'Collections.Generic.List[object]'
    foreach($row in $combined){$status=(Text $row[25]).ToUpperInvariant();$active=$status -notin @('CLOSED','CANCELLED / RETURNED')
     if($name -eq 'All Cases' -or ($active -and $name -eq 'Maker Distribution' -and (Text $row[18]) -and -not $row[20]) -or ($active -and $name -eq 'Checker Distribution' -and (Text $row[19]) -and -not $row[20]) -or ($active -and $name -eq 'Queries and Holds' -and ($status.StartsWith('HOLD') -or (Text $row[29]) -in @('PENDING','IN PROGRESS')))){$rows.Add($row)}
    }
    $s=$book.Worksheets.Item($name);try{WriteRows $s $rows ([int]$config.masterCapacity) 'Allocation'}finally{Release $s}
   }
   InfoSheet $book $key 'Allocation' $own.Count $carry.Count $undated
   $s=$book.Worksheets.Item('Sync Status');try{[void]$s.Range('A2:E10').ClearContents();WriteCells $s 'A10' ('Month '+$key+'; latest saved source data.')}finally{Release $s}
   $book.Application.Calculate();$target=Join-Path (Join-Path (Join-Path $root 'Month_Wise') (FolderName $key)) ('Allocation_'+$key+'.xlsx');Publish $book $target;$book=$null
  }finally{if($book){$book.Close($false);Release $book}}
  foreach($source in $config.sources){
   $owner=[string]$source.owner;$ownOffice=New-Object 'Collections.Generic.List[object]';foreach($row in $combined){if((Text $row[33]) -eq $owner){$ownOffice.Add($row)}}
   $book=$null;$s=$null
   try{$book=$app.Workbooks.Open([string]$groups[$owner].copy,0,$false);$s=$book.Worksheets.Item('Allocation');WriteRows $s $ownOffice ([int]$config.capacity) 'Allocation';Release $s;$s=$null;InfoSheet $book $key 'Allocation' $ownOffice.Count 0 $undated;$book.Application.Calculate();$folder=Join-Path (Join-Path (Join-Path $root 'Month_Wise') (FolderName $key)) 'BackOffice';Publish $book (Join-Path $folder (([IO.Path]::GetFileNameWithoutExtension([string]$source.file))+'_'+$key+'.xlsx'));$book=$null}
   finally{Release $s;if($book){$book.Close($false);Release $book}}
  }
 }
 Log ('Allocation: '+$all.Count+' source records retained; '+$keys.Count+' month folders updated.')
}
function MISConfigs([string]$root){
 $paths=New-Object 'Collections.Generic.List[string]';$paths.Add((Join-Path $root 'config.json'))
 $history=Join-Path $root 'History';if(Test-Path -LiteralPath $history){foreach($dir in (Get-ChildItem -LiteralPath $history -Directory|Sort-Object Name)){$p=Join-Path $dir.FullName 'config.json';if(Test-Path -LiteralPath $p){$paths.Add($p)}}}
 $statePath=Join-Path $root 'Month_State.json'
 if(Test-Path -LiteralPath $statePath){$state=ReadJson $statePath;$p=Join-Path (Join-Path $root $state.folder) 'config.json';if($p -ne $paths[0]){$paths.Add($p)}}
 return ,$paths
}
function MakeMIS($app,$settings,[string]$temp){
 $root=[string]$settings.misFolder
 if(Test-Path -LiteralPath (Join-Path $root 'Month_Transition.json')){throw 'MIS month switch is in progress; monthly reports retry after it finishes.'}
 $configs=MISConfigs $root;$bankRows=@{};$bankOrder=New-Object 'Collections.Generic.List[string]';$keys=@{};$latest=$null;$latestRoot=$null;$cap=0;$sourceIndex=0
 foreach($path in $configs){
  $config=ReadJson $path;$dataRoot=Split-Path -Parent $path;$cap=[math]::Max($cap,([int]$config.capacityRow-1));$latest=$config;$latestRoot=$dataRoot
  foreach($source in $config.sources){
   $sourceIndex++;$copy=Join-Path $temp ('mis_'+$sourceIndex+[IO.Path]::GetExtension([string]$source.file));Snapshot (Join-Path $dataRoot $source.file) $copy;$book=$null
   try{
    $book=$app.Workbooks.Open($copy,0,$true)
    foreach($bank in $source.sheets){
     if(-not $bankRows.ContainsKey([string]$bank)){$bankRows[[string]$bank]=@{};$bankOrder.Add([string]$bank)}
     $s=$book.Worksheets.Item([string]$bank);try{$rows=ReadRows $s ([int]$config.capacityRow-1) 44 'MIS'}finally{Release $s}
     foreach($row in $rows){
      $identity=Text $row[22]
      if($identity){$identity='ID|'+$identity}else{$identity=@((Text $source.owner),(Text $bank),(Text $row[0]),(Text $row[1]),(Text $row[3]),(Text $row[4]),(CaseMonth $row 'MIS'))|ConvertTo-Json -Compress}
      $bankRows[[string]$bank][$identity]=$row
     }
    }
   }finally{if($book){$book.Close($false);Release $book}}
  }
 }
 $total=0;$undated=0
 foreach($bank in $bankOrder){foreach($row in $bankRows[$bank].Values){$month=CaseMonth $row 'MIS';$keys[$month]=$true;$total++;if($month -eq 'Undated'){$undated++}}}
 $current=Get-Date -Format 'yyyy-MM';$keys[$current]=$true
 $template=Join-Path $temp 'MIS_Master.xlsx';Snapshot (Join-Path $latestRoot $latest.master) $template
 foreach($key in @($keys.Keys|Sort-Object)){
  $book=$null;$count=0;$carried=0
  try{
   $book=$app.Workbooks.Open($template,0,$false)
   foreach($bank in $bankOrder){
    $selected=New-Object 'Collections.Generic.List[object]'
    foreach($row in $bankRows[$bank].Values){$month=CaseMonth $row 'MIS';if($month -eq $key){$selected.Add($row);$count++}elseif($key -eq $current -and $month -ne 'Undated' -and $month -lt $current -and (PendingVisit $row 'MIS')){$selected.Add($row);$carried++}}
    $s=$book.Worksheets.Item($bank);try{WriteRows $s $selected $cap 'MIS'}finally{Release $s}
   }
   InfoSheet $book $key 'MIS' $count $carried $undated
   $s=$book.Worksheets.Item('Abstract');try{WriteCells $s 'N1' 'MIS Month';WriteCells $s 'N2' $key}finally{Release $s}
   foreach($pair in @(@('TAT Summary','B2'),@('Bank TAT Charts','B2'))){$s=$book.Worksheets.Item($pair[0]);try{WriteCells $s $pair[1] ($key+' - '+$pair[0])}finally{Release $s}}
   $s=$book.Worksheets.Item('Sync Status');try{WriteCells $s 'A2' ('Mumbai HO monthly report: '+$key);WriteCells $s 'A3' ('Latest saved source status; '+$carried+' opening pending visits. See Month Details.') }finally{Release $s}
   $book.Application.Calculate();$target=Join-Path (Join-Path (Join-Path $root 'Month_Wise') (FolderName $key)) ('MIS_'+$key+'.xlsx');Publish $book $target;$book=$null
  }finally{if($book){$book.Close($false);Release $book}}
 }
 Log ('MIS: '+$total+' distinct source records retained in monthly reports; '+$keys.Count+' month folders updated.')
}
function Signature($settings){
 $paths=New-Object 'Collections.Generic.List[string]'
 $a=ReadJson (Join-Path $settings.allocationFolder 'config.json');$paths.Add((Join-Path $settings.allocationFolder 'config.json'));foreach($s in $a.sources){$paths.Add((Join-Path $settings.allocationFolder $s.file))}
 foreach($p in (MISConfigs $settings.misFolder)){$paths.Add($p);$mc=ReadJson $p;$dir=Split-Path -Parent $p;foreach($s in $mc.sources){$paths.Add((Join-Path $dir $s.file))}}
 $sha=[Security.Cryptography.SHA256]::Create()
 try{$bits=New-Object 'Collections.Generic.List[string]';$bits.Add((Get-Date -Format 'yyyy-MM'));foreach($p in $paths){$f=Get-Item -LiteralPath $p;$bits.Add($f.FullName+'|'+$f.Length+'|'+$f.LastWriteTimeUtc.Ticks)};return [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($bits -join "`n"))))}finally{$sha.Dispose()}
}
$lock=$null;$app=$null
try{
 $lock=New-Object IO.FileStream((Join-Path $base '.month_wise.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
 $settings=ReadJson (Join-Path $base 'settings.json')
 foreach($name in @('allocationFolder','misFolder')){if(-not [IO.Path]::IsPathRooted([string]$settings.$name)){$settings.$name=[IO.Path]::GetFullPath((Join-Path $base ([string]$settings.$name)))}}
 if($Open){Start-Process explorer.exe -ArgumentList ('"'+(Join-Path $settings.allocationFolder 'Month_Wise')+'"');Start-Process explorer.exe -ArgumentList ('"'+(Join-Path $settings.misFolder 'Month_Wise')+'"');exit 0}
 $stop=Join-Path $base 'STOP_MONTH_WISE.flag';if(Test-Path -LiteralPath $stop){Remove-Item -LiteralPath $stop -Force}
 Log 'Mumbai HO month-wise reports. All live records are retained. Save office workbooks to update reports.'
 $last=''
 do{
  $temp=$null
  try{
   $stamp=Signature $settings
   if($stamp -ne $last){
    $temp=Join-Path ([IO.Path]::GetTempPath()) ('PCPL_MONTHS_'+[guid]::NewGuid().ToString('N'));[void](New-Item -ItemType Directory -Path $temp)
    $app=New-Object -ComObject Excel.Application;$app.Visible=$false;$app.DisplayAlerts=$false;$app.EnableEvents=$false;$app.AskToUpdateLinks=$false;$app.AutomationSecurity=3
    if([double]$app.Version -lt 14){throw 'Run on the master PC with Excel 2010 or later.'}
    MakeAllocation $app $settings $temp
    MakeMIS $app $settings $temp
    $last=$stamp
    Log 'Monthly report copies updated. Live files were opened read-only only.'
   }
  }catch{Log ('RETRY: '+$_.Exception.Message+'; line '+$_.InvocationInfo.ScriptLineNumber);if($Once){exit 1}}
  finally{if($app){$app.Quit();Release $app;$app=$null};if($temp -and (Test-Path -LiteralPath $temp)){Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue};[GC]::Collect();[GC]::WaitForPendingFinalizers()}
  if($Once){break}
  for($i=0;$i -lt 60;$i++){if(Test-Path -LiteralPath $stop){break};Start-Sleep -Seconds 1}
 }while(-not(Test-Path -LiteralPath $stop))
}catch{Log ('STOPPED: '+$_.Exception.Message);exit 1}
finally{if($lock){$lock.Dispose()}}
