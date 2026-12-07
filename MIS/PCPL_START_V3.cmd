@echo off
setlocal EnableExtensions
pushd "%~dp0"
if errorlevel 1 (
  echo Cannot access the folder. Check the shared network folder.
  pause
  exit /b 1
)
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -Command "$path=Join-Path (Get-Location) 'PCPL_REFRESH_V3.ps1'; $tokens=$null; $parseErrors=$null; $null=[System.Management.Automation.Language.Parser]::ParseFile($path,[ref]$tokens,[ref]$parseErrors); if($parseErrors){foreach($issue in $parseErrors){Write-Host ('Line '+$issue.Extent.StartLineNumber+': '+$issue.Message)}; exit 1}; Write-Host ('V3 syntax PASSED: '+$path); & $path; exit $LASTEXITCODE"
set "PCPL_V3_CODE=%ERRORLEVEL%"
popd
if not "%PCPL_V3_CODE%"=="0" pause
endlocal & exit /b %PCPL_V3_CODE%
