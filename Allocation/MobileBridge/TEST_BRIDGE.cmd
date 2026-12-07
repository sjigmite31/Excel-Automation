@echo off
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Run_Mobile_Bridge.ps1" -ValidateOnly
pause
