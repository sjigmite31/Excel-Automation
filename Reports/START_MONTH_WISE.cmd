@echo off
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Month_Wise.ps1"
if errorlevel 1 pause
