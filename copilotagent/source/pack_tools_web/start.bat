@echo off
setlocal
rem Starts the local web tool (http://127.0.0.1:8060/).
rem Python / JDK locations are read from config.bat in the project root.
rem Environment variables (PATH, JAVA_HOME) are not used.
rem Extra arguments are passed to app.py, e.g.  start.bat --port 8070 --no-browser

call "%~dp0..\..\config.bat"

if exist "%PYTHON_EXE%" goto run
echo ERROR: Python not found: "%PYTHON_EXE%"
echo Edit PYTHON_EXE in config.bat (project root) to the full path of python.exe.
pause
exit /b 1

:run
rem -E -s : ignore PYTHON* environment variables and user site-packages
"%PYTHON_EXE%" -E -s "%~dp0app.py" --jdk "%JDK_DIR%" %*
pause
