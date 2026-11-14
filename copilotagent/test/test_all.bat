@echo off
setlocal
rem Runs all tests in this folder. Set PYTHON_EXE / JDK_DIR in config.bat first.

set "failed=0"
call "%~dp0test_list_java.bat" --no-pause
if errorlevel 1 set /a failed+=1
echo.
call "%~dp0test_sample.bat" --no-pause
if errorlevel 1 set /a failed+=1
echo.
call "%~dp0test_web.bat" --no-pause
if errorlevel 1 set /a failed+=1
echo.
call "%~dp0test_list_class.bat" --no-pause
if errorlevel 1 set /a failed+=1
echo.

if "%failed%"=="0" goto ok
echo ==== RESULT: %failed% test(s) FAILED ====
set "result=1"
goto end

:ok
echo ==== RESULT: all 4 tests PASSED ====
set "result=0"

:end
if /I not "%~1"=="--no-pause" pause
exit /b %result%
