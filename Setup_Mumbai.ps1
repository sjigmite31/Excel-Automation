$ErrorActionPreference='Stop'
$base=Split-Path -Parent $MyInvocation.MyCommand.Path
function SaveJson($path,$value){$value|ConvertTo-Json -Depth 20|Set-Content -LiteralPath $path -Encoding UTF8}
$allocation=Join-Path $base 'Allocation';$mis=Join-Path $base 'MIS'
foreach($p in @((Join-Path $allocation 'config.json'),(Join-Path $mis 'config.json'))){if(-not(Test-Path -LiteralPath $p)){throw 'Extract the complete PCPL_Mumbai_HO folder first.'}}
$settingsPath=Join-Path $mis 'Allocation_Sync_Settings.json';$s=Get-Content -LiteralPath $settingsPath -Raw|ConvertFrom-Json;$s.allocationFolder='../Allocation';$s.misFolder='.';SaveJson $settingsPath $s
$p=Join-Path $allocation 'MobileBridge\Bridge_Settings.json'
if(Test-Path -LiteralPath $p){$s=Get-Content -LiteralPath $p -Raw|ConvertFrom-Json;$shared=[string]$s.sharedAllocationFolder
 if($allocation.StartsWith('\\')){$shared=$allocation}
 elseif($shared -match '\\PCPL_Allocation$'){$shared=Join-Path (Split-Path -Parent $shared) 'PCPL_Mumbai_HO\Allocation'}
 elseif(-not $shared){$shared=$allocation}
 $s.allocationFolder=$shared;$s.previousVisitFolder=Join-Path $shared 'Site_Visits';$s.sharedAllocationFolder=$shared;SaveJson $p $s}
# Only configuration paths change; no data workbook is opened or rewritten here.
[void](New-Item -ItemType Directory -Path (Join-Path $allocation 'Month_Wise') -Force)
[void](New-Item -ItemType Directory -Path (Join-Path $mis 'Month_Wise') -Force)
Write-Host ('Mumbai HO ready: '+$base)
