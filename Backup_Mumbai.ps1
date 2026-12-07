$ErrorActionPreference='Stop'
$base=Split-Path -Parent $MyInvocation.MyCommand.Path
$root='\\Server\d\PCPL_Backups\Mumbai_HO'
$target=Join-Path $root (Get-Date -Format 'yyyy-MM-dd_HHmmss')
try{
 [void](New-Item -ItemType Directory -Path $target -Force)
 $logPath=Join-Path $base 'Backup_Last.log'
 & robocopy.exe $base $target /E /XJ /R:2 /W:2 /XF '*.lock' '~$*' '*.tmp' ('/LOG:'+ $logPath)
 if($LASTEXITCODE -ge 8){throw ('Backup incomplete; robocopy code '+$LASTEXITCODE)}
 Write-Host ('Backup completed: '+$target)
}catch{Write-Host $_.Exception.Message;exit 1}
