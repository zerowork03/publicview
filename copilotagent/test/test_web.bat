@echo off
setlocal
rem Test 3: the real source\pack_tools_web\start.bat starts the web tool with config.bat,
rem finds java / javap / cfr.jar in JDK_DIR and serves the page.
rem check_web.py runs "start.bat --no-browser --port 18070", checks it, then stops it.

call "%~dp0..\config.bat"
set "JAVA_HOME=C:\nonexistent"
set "CLASSPATH=C:\nonexistent.jar"
set "_JAVA_OPTIONS=-Xmx1k"
set "PATH=%SystemRoot%\system32;%SystemRoot%"

echo === Test 3: web tool
if exist "%PYTHON_EXE%" goto run
echo ERROR: Python not found: "%PYTHON_EXE%"
goto fail

:run
"%PYTHON_EXE%" -E -s "%~dp0..\source\sample_test\check_web.py" --jdk "%JDK_DIR%"
if errorlevel 1 goto fail
echo [PASS] Test 3: web tool
set "result=0"
goto end

:fail
echo [FAIL] Test 3: web tool
set "result=1"

:end
if /I not "%~1"=="--no-pause" pause
exit /b %result%
