@echo off
rem Installs Python 3.13, Java JDK 21 and GCC/G++ on this PC for Exam Room Builder (offline, all users).
rem Asks for administrator rights. Takes a few minutes.
net session >nul 2>&1
if %errorlevel% neq 0 goto elevate
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install_Compilers.ps1"
echo.
pause
goto :eof
:elevate
echo Asking for administrator rights ...
powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
