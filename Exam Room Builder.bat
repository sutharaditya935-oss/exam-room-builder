@echo off
rem Opens the Exam Room Builder (faculty app). PowerShell by its full path: on some PCs an installer has broken PATH.
set "EXAMPS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%EXAMPS%" set "EXAMPS=powershell"
start "" "%EXAMPS%" -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0ExamBuilder.ps1"
