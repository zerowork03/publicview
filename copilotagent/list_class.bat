@echo off
setlocal
rem Class folder (or .jar) -> class/method list CSV (same columns as list_java.bat).
rem The classes are decompiled with CFR (lib\cfr.jar), then analysed with the JDK syntax tree.
rem Usage: list_class.bat [class_folder_or_jar] [output_folder] [--no-pause]
rem   class_folder: the package root, e.g. target\classes or WEB-INF\classes
rem Python / JDK locations are read from config.bat (same folder).
rem PowerShell and environment variables (PATH, JAVA_HOME) are not used.

call "%~dp0config.bat"

set "TARGET=%~1"
set "OUTPUT_FOLDER=%~2"
if not defined TARGET set /p "TARGET=Class folder or .jar (paste path): "
if defined TARGET set "TARGET=%TARGET:"=%"
if not defined OUTPUT_FOLDER set "OUTPUT_FOLDER=%~dp0output\class_list"

if exist "%PYTHON_EXE%" goto run
echo ERROR: Python not found: "%PYTHON_EXE%"
echo Edit PYTHON_EXE in config.bat to the full path of python.exe.
set "result=1"
goto end

:run
rem -E -s : ignore PYTHON* environment variables and user site-packages
"%PYTHON_EXE%" -E -s "%~dp0source\skill_scripts\list_class.py" "%TARGET%" --out "%OUTPUT_FOLDER%" --jdk "%JDK_DIR%"
set "result=%errorlevel%"

:end
if /I not "%~3"=="--no-pause" pause
exit /b %result%
