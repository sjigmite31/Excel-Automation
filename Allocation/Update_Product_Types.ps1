$ErrorActionPreference='Stop'
$root=Split-Path -Parent $MyInvocation.MyCommand.Path
$excel=$null;$book=$null;$lock=$null
try{
 $lock=New-Object IO.FileStream((Join-Path $root '.product_type_update.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
 $config=Get-Content -LiteralPath (Join-Path $root 'config.json') -Raw|ConvertFrom-Json
 # Assign the JSON root array directly. Wrapping the pipeline in @() nests
 # the root array on Windows PowerShell 5.1 and joins every type into one cell.
 $parsed=Get-Content -LiteralPath (Join-Path $root 'product-types.json') -Raw|ConvertFrom-Json
 $products=New-Object 'Collections.Generic.List[string]'
 foreach($value in $parsed){if($value -isnot [string] -or [string]::IsNullOrWhiteSpace($value)){throw 'Each product type must be a non-empty JSON string.'};$products.Add($value)}
 if($products.Count -lt 1 -or $products.Count -gt 500){throw 'Product list must contain between 1 and 500 separate options.'}
 foreach($source in $config.sources){$h=$null
  try{$h=New-Object IO.FileStream((Join-Path $root $source.file),[IO.FileMode]::Open,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)}
  catch{throw ($source.owner+': save and close its workbook and stop its helper, then retry.')}
  finally{if($h){$h.Dispose()}}
 }
 $backup=Join-Path $root ('Backups\Before_Product_List_'+(Get-Date -Format 'yyyyMMdd_HHmmss')+'_'+[guid]::NewGuid().ToString('N').Substring(0,6));[void](New-Item -ItemType Directory -Path $backup -Force)
 $excel=New-Object -ComObject Excel.Application;$excel.Visible=$false;$excel.DisplayAlerts=$false;$excel.AutomationSecurity=3;$excel.AskToUpdateLinks=$false
 foreach($source in $config.sources){
  $path=Join-Path $root $source.file;Copy-Item -LiteralPath $path -Destination (Join-Path $backup ($source.owner+'_Allocation.xlsx'))
  $book=$excel.Workbooks.Open([string]$path,0,$false);if($book.ReadOnly){throw ($source.owner+': workbook is read-only.')}
  $list=$book.Worksheets.Item('BanksTypes');$list.Range('B2:B501').ClearContents()|Out-Null
  for($i=0;$i -lt $products.Count;$i++){$list.Cells.Item(($i+2),2).Value2=$products[$i]}
  $body=$list.Range('A2:E'+($products.Count+1));$body.Font.Name='Arial';$body.Font.Size=10;$body.RowHeight=26
  # A named list keeps Excel 2010 validation independent of the other sheet.
  try{$book.Names.Item('PCPL_CaseTypes').Delete()}catch{}
  [void]$book.Names.Add('PCPL_CaseTypes','=OFFSET(BanksTypes!$B$2,0,0,MAX(1,COUNTA(BanksTypes!$B$2:$B$501)),1)')
  $s=$book.Worksheets.Item('Allocation');$v=$s.Range('D2:D501').Validation;$v.Delete();$v.Add(3,1,1,'=PCPL_CaseTypes');$v.IgnoreBlank=$true;$v.InCellDropdown=$true;$v.ShowError=$false
  for($i=0;$i -lt $products.Count;$i++){if([string]$list.Cells.Item(($i+2),2).Value2 -cne $products[$i]){throw 'Product rows did not match the supplied list; this workbook was not saved.'}}
  $book.Save();$book.Close($false);$book=$null;Write-Host ($source.owner+': '+$products.Count+' SEPARATE product options installed; case entries retained.')
 }
 Write-Host 'DONE. Open START_ANKIT.cmd and select ONE product again in D2.'
 Write-Host 'An existing cell containing the old combined list is retained until you reselect the correct product.'
 Write-Host ('Backups: '+$backup)
}catch{Write-Host ('PRODUCT UPDATE STOPPED: '+$_.Exception.Message);exit 1}
finally{if($book){try{$book.Close($false)}catch{}};if($excel){try{$excel.Quit()}catch{}};if($lock){$lock.Dispose()};[GC]::Collect();[GC]::WaitForPendingFinalizers()}
