@echo off
rem Repairs the system PATH (puts back the Windows folders). Asks for administrator rights. Makes a backup first.
title Repair PATH
set "EXAMPS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%~dp0Repair_PATH.ps1" (
  echo   Repair_PATH.ps1 was not found next to this file - extract the whole zip first.
  pause
  goto :eof
)
net session >nul 2>&1
if errorlevel 1 (
  echo   Asking for administrator rights - click "Yes".
  set "REPAIR_BAT=%~f0"
  "%EXAMPS%" -NoProfile -Command "Start-Process -FilePath $env:REPAIR_BAT -Verb RunAs"
  goto :eof
)
set "DOCTOR_DIR=%~dp0"
"%EXAMPS%" -NoProfile -ExecutionPolicy Bypass -Command "try { & ([scriptblock]::Create([IO.File]::ReadAllText($env:DOCTOR_DIR + 'Repair_PATH.ps1'))) } catch { Write-Host ('  Repair stopped: ' + $_) -ForegroundColor Red; exit 9 }; exit $LASTEXITCODE"
echo.
pause
