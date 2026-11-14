@echo off
setlocal
rem Test 2: integration tests (compile, CFR decompile, recompile, list, trace, pack).
rem Runs source\sample_test\run_tests.py with JDK_DIR from config.bat.
rem Note: this also rewrites doc\sample_test_report.md with the latest result.

call "%~dp0..\config.bat"
set "JAVA_HOME=C:\nonexistent"
set "CLASSPATH=C:\nonexistent.jar"
set "_JAVA_OPTIONS=-Xmx1k"
set "PATH=%SystemRoot%\system32;%SystemRoot%"

echo === Test 2: integration tests (sample_test)
if exist "%PYTHON_EXE%" goto run
echo ERROR: Python not found: "%PYTHON_EXE%"
goto fail

:run
"%PYTHON_EXE%" -E -s "%~dp0..\source\sample_test\run_tests.py" "%JDK_DIR%"
if errorlevel 1 goto fail
echo [PASS] Test 2: all checks passed (details: doc\sample_test_report.md)
set "result=0"
goto end

:fail
echo [FAIL] Test 2: integration tests
set "result=1"

:end
if /I not "%~1"=="--no-pause" pause
exit /b %result%
