@echo off
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0View_Master.ps1" -Sheet "Maker Distribution"
pause
