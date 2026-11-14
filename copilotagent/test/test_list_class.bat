@echo off
setlocal
rem Test 4: list_class.bat (class folder) gives the same symbols CSV as list_java.bat (source folder),
rem and the comments CSV lists every comment (Javadoc, // and block) as it is (javac tokenizer).
rem   1. compile source\sample_test\java_comments into classes (javac -g from JDK_DIR)
rem   2. list_java.bat  on the source folder -> from_source
rem   3. list_class.bat on the class folder  -> from_class
rem   4. compare the CSV files

call "%~dp0..\config.bat"
set "JAVA_HOME=C:\nonexistent"
set "CLASSPATH=C:\nonexistent.jar"
set "_JAVA_OPTIONS=-Xmx1k"
set "PATH=%SystemRoot%\system32;%SystemRoot%"

set "SRC=%~dp0..\source\sample_test\java_comments"
set "CHECK=%~dp0..\source\sample_test\check_class_list.py"
set "OUT=%~dp0..\output\test_list_class"
if exist "%OUT%" rmdir /s /q "%OUT%"

echo === Test 4: list_class.bat vs list_java.bat
if exist "%PYTHON_EXE%" goto run
echo ERROR: Python not found: "%PYTHON_EXE%"
goto fail

:run
"%PYTHON_EXE%" -E -s "%CHECK%" prepare --jdk "%JDK_DIR%" --src "%SRC%" --out "%OUT%"
if errorlevel 1 goto fail
call "%~dp0..\list_java.bat" "%SRC%" "%OUT%\from_source" --no-pause
if errorlevel 1 goto fail
call "%~dp0..\list_class.bat" "%OUT%\classes" "%OUT%\from_class" --no-pause
if errorlevel 1 goto fail
echo.
"%PYTHON_EXE%" -E -s "%CHECK%" compare --out "%OUT%"
if errorlevel 1 goto fail
echo [PASS] Test 4: class CSV matches source CSV (CSV files are in %OUT%)
set "result=0"
goto end

:fail
echo [FAIL] Test 4: list_class.bat vs list_java.bat
set "result=1"

:end
if /I not "%~1"=="--no-pause" pause
exit /b %result%
