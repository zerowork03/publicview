@echo off
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0source\skill_scripts\list_java.ps1" -SourceRoot "%~1" -OutputFolder "%~2"
set "result=%errorlevel%"
if /I not "%~3"=="--no-pause" pause
exit /b %result%
