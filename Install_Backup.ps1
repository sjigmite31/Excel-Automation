$ErrorActionPreference='Stop'
$base=Split-Path -Parent $MyInvocation.MyCommand.Path
$action=New-ScheduledTaskAction -Execute 'powershell.exe' -Argument ('-NoProfile -ExecutionPolicy Bypass -File "'+(Join-Path $base 'Backup_Mumbai.ps1')+'"')
$trigger=New-ScheduledTaskTrigger -Daily -At '17:00'
$settings=New-ScheduledTaskSettingsSet -StartWhenAvailable
Register-ScheduledTask -TaskName 'PCPL_Mumbai_HO_Daily_Backup' -Action $action -Trigger $trigger -Settings $settings -Description 'Complete Mumbai HO Allocation and MIS backup at 5 PM. Requires access to Server share.' -Force|Out-Null
Write-Host 'Daily 5 PM backup installed for the currently signed-in Windows user.'
