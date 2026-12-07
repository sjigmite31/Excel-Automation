@echo off
setlocal
pushd "%~dp0"
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -Command "$bad=$false; Get-ChildItem -LiteralPath (Get-Location) -Filter '*.ps1' | ForEach-Object { $t=$null; $e=$null; $null=[System.Management.Automation.Language.Parser]::ParseFile($_.FullName,[ref]$t,[ref]$e); if($e){$bad=$true; $e | ForEach-Object { Write-Host $_.Message }} }; if($bad){exit 1}; & '.\Run_Mobile_Bridge.ps1'; exit $LASTEXITCODE"
set "PCPL_BRIDGE_EXIT=%ERRORLEVEL%"
popd
if not "%PCPL_BRIDGE_EXIT%"=="0" pause
endlocal & exit /b %PCPL_BRIDGE_EXIT%
