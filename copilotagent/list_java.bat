@echo off
setlocal
rem Java source folder -> class/method list CSV.
rem Usage: list_java.bat [source_folder] [output_folder] [--no-pause]
rem Python / JDK locations are read from config.bat (same folder).
rem PowerShell and environment variables (PATH, JAVA_HOME) are not used.

call "%~dp0config.bat"

set "SOURCE_ROOT=%~1"
set "OUTPUT_FOLDER=%~2"
if not defined SOURCE_ROOT set /p "SOURCE_ROOT=Java source folder (paste path): "
if defined SOURCE_ROOT set "SOURCE_ROOT=%SOURCE_ROOT:"=%"
if not defined OUTPUT_FOLDER set "OUTPUT_FOLDER=%~dp0output\java_list"

if exist "%PYTHON_EXE%" goto run
echo ERROR: Python not found: "%PYTHON_EXE%"
echo Edit PYTHON_EXE in config.bat to the full path of python.exe.
set "result=1"
goto end

:run
rem -E -s : ignore PYTHON* environment variables and user site-packages
"%PYTHON_EXE%" -E -s "%~dp0source\skill_scripts\list_java.py" "%SOURCE_ROOT%" --out "%OUTPUT_FOLDER%" --jdk "%JDK_DIR%"
set "result=%errorlevel%"

:end
if /I not "%~3"=="--no-pause" pause
exit /b %result%
