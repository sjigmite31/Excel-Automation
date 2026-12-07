$ErrorActionPreference='Stop'
$root=Split-Path -Parent $MyInvocation.MyCommand.Path
$excel=$null;$book=$null;$lock=$null
try{
 $lock=New-Object IO.FileStream((Join-Path $root '.dropdown_repair.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
 $config=Get-Content -LiteralPath (Join-Path $root 'config.json') -Raw|ConvertFrom-Json
 $excel=New-Object -ComObject Excel.Application;$excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
 if([double]$excel.Version -lt 14){throw 'Excel 2010 or later is required.'}
 $backup=Join-Path $root ('Backups\DropdownRepair_'+(Get-Date -Format 'yyyyMMdd_HHmmss'));[void](New-Item -ItemType Directory -Path $backup -Force)
 $specs=@(
  @('O','Engineers','People','A'),@('S','Makers','People','C'),@('T','Checkers','People','D'),
  @('X','Banks','BanksTypes','A'),@('D','CaseTypes','BanksTypes','B'),@('Z','Statuses','BanksTypes','C'),
  @('Q','Received','BanksTypes','D'),@('AD','Revisions','BanksTypes','E')
 )
 # Check all targets before changing any workbook.
 foreach($source in $config.sources){
  $path=Join-Path $root $source.file;$handle=$null
  try{$handle=New-Object IO.FileStream($path,[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)}
  catch{throw ($source.owner+': workbook is open or unavailable. Save and close all allocation workbooks and helpers before retrying.')}
  finally{if($handle){$handle.Dispose()}}
 }
 foreach($source in $config.sources){
  $path=Join-Path $root $source.file;Copy-Item -LiteralPath $path -Destination (Join-Path $backup ($source.owner+'_Allocation.xlsx'))
  $book=$excel.Workbooks.Open([string]$path,0,$false);if($book.ReadOnly){throw ($source.owner+': workbook opened read-only; close any other copy and retry.')}
  $s=$book.Worksheets.Item('Allocation')
  foreach($spec in $specs){
   $col=$spec[0];$name='PCPL_'+$spec[1];$src=$spec[2];$letter=$spec[3]
   $ref='=OFFSET('+ $src+'!$'+$letter+'$2,0,0,MAX(1,COUNTA('+$src+'!$'+$letter+'$2:$'+$letter+'$501)),1)'
   try{$book.Names.Item($name).Delete()}catch{}
   [void]$book.Names.Add($name,$ref)
   $v=$s.Range($col+'2:'+$col+'501').Validation;$v.Delete();$v.Add(3,1,1,('='+$name))
   $v.IgnoreBlank=$true;$v.InCellDropdown=$true;$v.ShowError=$false;$v.ShowInput=$false
   $test=$excel.Evaluate($ref);if($null -eq $test){throw ('Named list could not be evaluated: '+$name)}
  }
  $book.Save();$book.Close($false);$book=$null
  Write-Host ($source.owner+': eight dropdowns repaired; case entries preserved.')
 }
 Write-Host 'DONE. Open START_ANKIT.cmd and check Site Engineer Name in O2.'
 Write-Host ('Backups: '+$backup)
}catch{Write-Host ('REPAIR STOPPED: '+$_.Exception.Message);exit 1}
finally{
 if($book){try{$book.Close($false)}catch{}}
 if($excel){try{$excel.Quit()}catch{}}
 if($lock){$lock.Dispose()};[GC]::Collect();[GC]::WaitForPendingFinalizers()
}
