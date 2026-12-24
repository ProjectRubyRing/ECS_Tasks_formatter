@echo off
setlocal
rem Collect several task definitions: copy them one by one, then press Enter to create one workbook.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on.
cd /d "%~dp0"
set "PSModulePath="
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Convert-EcsTaskDefinition.ps1" -Collect %*
set "ECS_RC=%ERRORLEVEL%"
echo.
pause
exit /b %ECS_RC%
