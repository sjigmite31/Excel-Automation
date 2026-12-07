@echo off
powershell.exe -NoProfile -Command "New-Item -ItemType File -Path (Join-Path '%~dp0' 'STOP.flag') -Force | Out-Null; Write-Host 'Stop requested. Current downloads finish first.'"
pause
