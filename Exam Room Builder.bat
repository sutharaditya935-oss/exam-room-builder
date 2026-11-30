@echo off
rem Opens the Exam Room Builder (faculty app).
start "" powershell -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0ExamBuilder.ps1"
