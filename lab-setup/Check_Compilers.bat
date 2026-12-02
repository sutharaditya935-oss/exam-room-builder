@echo off
rem Shows whether Python, Java and GCC/G++ are installed and working on this PC (changes nothing).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install_Compilers.ps1" -Verify
echo.
pause
