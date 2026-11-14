@echo off
setlocal
rem Test 1: list_java.bat on the sample Java sources.
rem Uses only config.bat (project root). Misleading Java/PATH environment
rem variables are set on purpose to prove they are ignored.

call "%~dp0..\config.bat"
set "JAVA_HOME=C:\nonexistent"
set "CLASSPATH=C:\nonexistent.jar"
set "_JAVA_OPTIONS=-Xmx1k"
set "PATH=%SystemRoot%\system32;%SystemRoot%"

set "OUT=%~dp0..\output\test_list_java"
if exist "%OUT%" rmdir /s /q "%OUT%"

echo === Test 1: list_java.bat
call "%~dp0..\list_java.bat" "%~dp0..\source\sample_test\java" "%OUT%" --no-pause
if errorlevel 1 goto fail
dir /b "%OUT%\*.csv" >nul 2>&1
if errorlevel 1 goto fail
for %%F in ("%OUT%\*.csv") do type "%%F"
echo.
echo [PASS] Test 1: CSV created in %OUT%
set "result=0"
goto end

:fail
echo [FAIL] Test 1: list_java.bat
set "result=1"

:end
if /I not "%~1"=="--no-pause" pause
exit /b %result%
