@echo off
setlocal
rem Convert the ECS task definition JSON in the clipboard to an Excel workbook and open it.
rem ExecutionPolicy is bypassed for this process only (no system setting is changed).
rem PSModulePath is cleared because a PowerShell 7 window passes its own module path on.
cd /d "%~dp0"
set "PSModulePath="
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Convert-EcsTaskDefinition.ps1" -Clipboard %*
set "ECS_RC=%ERRORLEVEL%"
echo.
pause
exit /b %ECS_RC%
