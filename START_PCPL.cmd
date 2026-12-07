@echo off
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0PCPL_App.ps1"
if errorlevel 1 pause
