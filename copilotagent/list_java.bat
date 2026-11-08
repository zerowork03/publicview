@echo off
setlocal
rem Edit these two paths to match your local Python and JDK installations.
rem These settings apply only to this batch run; no Windows environment setup is needed.
set "PYTHON_PATH=%~dp0python\python.exe"
set "JDK_PATH=%~dp0jdk8"

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0source\skill_scripts\list_java.ps1" -SourceRoot "%~1" -OutputFolder "%~2" -PythonExe "%PYTHON_PATH%" -JdkPath "%JDK_PATH%"
set "result=%errorlevel%"
if /I not "%~3"=="--no-pause" pause
exit /b %result%
