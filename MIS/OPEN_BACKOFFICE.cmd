@echo off
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0PCPL_OPEN_MONTH.ps1" -Mode BackOffice
if errorlevel 1 pause
