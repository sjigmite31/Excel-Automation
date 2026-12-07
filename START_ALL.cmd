@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup_Mumbai.ps1"
if errorlevel 1 goto failed
start "PCPL Allocation Master" "%~dp0Allocation\START_MASTER.cmd"
start "PCPL MIS Master" "%~dp0MIS\PCPL_START_V3.cmd"
start "PCPL Month Reports" "%~dp0Reports\START_MONTH_WISE.cmd"
exit /b 0
:failed
pause
exit /b 1
