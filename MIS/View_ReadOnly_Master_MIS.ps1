param([int]$IntervalSeconds=60)
$ErrorActionPreference='Stop'
$control=Split-Path -Parent $MyInvocation.MyCommand.Path
$session=Join-Path ([IO.Path]::GetTempPath()) ('PCPL_MIS_VIEW_'+[guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $session)
$excel=$null;$view=$null;$candidate=$null;$shownPath=$null;$candidatePath=$null
function Log([string]$message){$line=(Get-Date -Format 'HH:mm:ss')+' '+$message;Write-Host $line;Add-Content -LiteralPath (Join-Path $session 'Viewer.log') -Value $line -Encoding UTF8}
function Current-Master {
 $root=$control;$name='Master_MIS.xlsx'
 if(Test-Path -LiteralPath (Join-Path $control 'Month_Transition.json')){throw 'Monthly switch is in progress; keeping the currently displayed snapshot.'}
 if(Test-Path -LiteralPath (Join-Path $control 'Month_State.json')){
  $state=Get-Content -LiteralPath (Join-Path $control 'Month_State.json') -Raw|ConvertFrom-Json
  $root=[IO.Path]::GetFullPath((Join-Path $control ([string]$state.folder)));$name=[string]$state.master
  $boundary=[IO.Path]::GetFullPath($control).TrimEnd('\')
  if($root -ne $boundary -and -not $root.StartsWith($boundary+'\',[StringComparison]::OrdinalIgnoreCase)){throw 'Active month is outside the MIS program folder.'}
 }else{
  $config=Get-Content -LiteralPath (Join-Path $control 'config.json') -Raw|ConvertFrom-Json;$name=[string]$config.master
 }
 if([IO.Path]::GetFileName($name) -ne $name){throw 'Invalid master filename.'}
 $path=Join-Path $root $name;$f=Get-Item -LiteralPath $path
 return [pscustomobject]@{path=$path;signature=($path+'|'+$f.LastWriteTimeUtc.Ticks+'|'+$f.Length);modified=$f.LastWriteTime}
}
function Copy-StableMaster($source,[string]$destination){
 $inputStream=New-Object IO.FileStream($source.path,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
 try{$out=[IO.File]::Create($destination);try{$inputStream.CopyTo($out)}finally{$out.Dispose()}}finally{$inputStream.Dispose()}
 $after=Current-Master
 if($after.signature -cne $source.signature){throw 'Master was saving during the copy; retrying shortly.'}
}
function Viewer-Open {
 try{return $excel.Workbooks.Count -gt 0}
 catch{if($_.Exception.Message -match '0x800706BA|0x80010108|0x800401FD|disconnected|RPC server'){return $false};return $true}
}
function Remember-View($workbook){
 $state=[pscustomobject]@{sheet='Abstract';cell='A1';scrollRow=1;scrollColumn=1;zoom=100;filters=(New-Object 'Collections.Generic.List[object]')}
 try{$state.sheet=[string]$workbook.ActiveSheet.Name;$state.cell=[string]$excel.ActiveCell.Address();$state.scrollRow=$workbook.Windows.Item(1).ScrollRow;$state.scrollColumn=$workbook.Windows.Item(1).ScrollColumn;$state.zoom=$workbook.Windows.Item(1).Zoom}catch{}
 foreach($sheet in $workbook.Worksheets){
  if(-not $sheet.FilterMode -or -not $sheet.AutoFilterMode){continue}
  $filter=$sheet.AutoFilter
  for($i=1;$i -le $filter.Filters.Count;$i++){
   $f=$filter.Filters.Item($i);if(-not $f.On){continue}
   $one=[Type]::Missing;$two=[Type]::Missing;$op=0
   try{$one=$f.Criteria1}catch{};try{$two=$f.Criteria2}catch{};try{$op=[int]$f.Operator}catch{}
   $state.filters.Add([pscustomobject]@{sheet=[string]$sheet.Name;range=[string]$filter.Range.Address();field=$i;one=$one;two=$two;operator=$op})
  }
 }
 return $state
}
function Prepare-PrivateView($workbook,$state){
 # All protection applies to this private, read-only snapshot, never the live master.
 foreach($sheet in $workbook.Worksheets){if($sheet.FilterMode){try{$sheet.ShowAllData()}catch{}}}
 if($state){
  foreach($f in $state.filters){
   try{[void]$workbook.Worksheets.Item($f.sheet).Range($f.range).AutoFilter($f.field,$f.one,$f.operator,$f.two)}
   catch{Log ('Could not restore a filter on '+$f.sheet+': '+$_.Exception.Message)}
  }
 }
 foreach($sheet in $workbook.Worksheets){
  # Lock cell contents while allowing existing filter dropdowns to be used.
  $sheet.UsedRange.Locked=$true
  [void]$sheet.Protect('', $true,$true,$true,$true, $false,$false,$false,$false,$false,$false,$false,$false, $false,$true,$false)
 }
 [void]$workbook.Protect('', $true,$false)
 $name='Abstract';if($state){$name=$state.sheet}
 try{$workbook.Worksheets.Item($name).Activate()}catch{$workbook.Worksheets.Item('Abstract').Activate()}
 if($state){try{$excel.ActiveSheet.Range($state.cell).Select();$workbook.Windows.Item(1).ScrollRow=$state.scrollRow;$workbook.Windows.Item(1).ScrollColumn=$state.scrollColumn;$workbook.Windows.Item(1).Zoom=$state.zoom}catch{}}
 $workbook.Saved=$true
}
try{
 if($IntervalSeconds -lt 10){throw 'Viewer interval must be at least 10 seconds.'}
 $source=Current-Master;$shownPath=Join-Path $session 'Master_View_0.xlsx';Copy-StableMaster $source $shownPath
 $excel=New-Object -ComObject Excel.Application;$excel.Visible=$true;$excel.DisplayAlerts=$false;$excel.EnableEvents=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
 if([double]$excel.Version -lt 14){throw 'Use the main PC or another Windows PC with Excel 2010 or later.'}
 $view=$excel.Workbooks.Open([string]$shownPath,0,$true)
 if(-not $view.ReadOnly){throw 'The private master snapshot did not open read-only.'}
 Prepare-PrivateView $view $null
 $signature=$source.signature;$cycle=0
 $excel.Caption='PCPL Master MIS - Read Only Viewer'
 $excel.StatusBar='READ ONLY - saved master '+$source.modified.ToString('dd-MM-yyyy HH:mm:ss')
 Log ('Viewing saved master: '+$source.path)
 Log 'Read-only cell protection is active. Keep this helper open. The main PC must keep PCPL_START_V3.cmd running.'
 Log 'Every 60 seconds this viewer checks for a newer saved master. Unsaved back-office edits are not visible.'
 while(Viewer-Open){
  $delay=$IntervalSeconds
  try{
   $source=Current-Master
   if($source.signature -cne $signature){
    $state=Remember-View $view;$cycle++
    $candidatePath=Join-Path $session ('Master_View_'+$cycle+'.xlsx');Copy-StableMaster $source $candidatePath
    $excel.ScreenUpdating=$false
    try{
     # Reload the complete saved workbook so all bank tabs, formulas and chart caches agree.
     $candidate=$excel.Workbooks.Open([string]$candidatePath,0,$true)
     if(-not $candidate.ReadOnly){throw 'Refresh snapshot did not open read-only.'}
     Prepare-PrivateView $candidate $state
     $view.Close($false);$view=$candidate;$candidate=$null
     if($shownPath -and (Test-Path -LiteralPath $shownPath)){Remove-Item -LiteralPath $shownPath -Force -ErrorAction SilentlyContinue}
     $shownPath=$candidatePath;$candidatePath=$null;$signature=$source.signature
    }finally{$excel.ScreenUpdating=$true}
    $excel.StatusBar='READ ONLY - saved master '+$source.modified.ToString('dd-MM-yyyy HH:mm:ss')+'; viewer refreshed '+(Get-Date -Format 'HH:mm:ss')
    Log ('Viewer refreshed from saved master: '+$source.modified.ToString('dd-MM-yyyy HH:mm:ss'))
   }else{$excel.StatusBar='READ ONLY - no newer saved master. Checked '+(Get-Date -Format 'HH:mm:ss')+'. Main PCPL_START_V3.cmd must keep running.'}
  }catch{
   if(-not(Viewer-Open)){break}
   Log ('Refresh waiting: '+$_.Exception.Message);$delay=5
   try{$excel.StatusBar='READ ONLY - refresh waiting; current snapshot retained. See viewer helper.'}catch{}
  }finally{
   if($candidate){try{$candidate.Close($false)}catch{};$candidate=$null}
   if($candidatePath -and (Test-Path -LiteralPath $candidatePath)){Remove-Item -LiteralPath $candidatePath -Force -ErrorAction SilentlyContinue};$candidatePath=$null
  }
  for($i=0;$i -lt $delay;$i++){Start-Sleep -Seconds 1;if(-not(Viewer-Open)){break}}
 }
}catch{Log ('VIEWER STOPPED: '+$_.Exception.Message);exit 1}
finally{
 if($view){try{$view.Close($false)}catch{}}
 if($candidate){try{$candidate.Close($false)}catch{}}
 if($excel){try{$excel.StatusBar=$false;$excel.Quit()}catch{}}
 [GC]::Collect();[GC]::WaitForPendingFinalizers()
 if(Test-Path -LiteralPath $session){Remove-Item -LiteralPath $session -Recurse -Force -ErrorAction SilentlyContinue}
}
