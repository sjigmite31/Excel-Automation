@echo off
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0PCPL_OPEN_MONTH.ps1" -Mode Folder
if errorlevel 1 pause
