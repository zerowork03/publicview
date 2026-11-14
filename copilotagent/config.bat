@echo off
rem ==================================================================
rem  Python / JDK location settings. Edit ONLY this file.
rem  (list_java.bat, list_class.bat, source\pack_tools_web\start.bat
rem   and test\*.bat all read this file.)
rem
rem   PYTHON_EXE : full path of python.exe (Python 3.10 or later)
rem   JDK_DIR    : JDK folder that contains bin\java.exe, bin\javac.exe
rem                and bin\javap.exe (the folder ABOVE bin). Not a JRE.
rem
rem  Windows environment variables such as PATH and JAVA_HOME are NOT
rem  used. Only the two paths below are used.
rem
rem  Notes:
rem   - Do not add extra quotes inside the value: set "NAME=C:\a b\c"
rem   - Spaces and ( ) in the path are OK.
rem   - If the path contains Japanese characters, save this file as
rem     ANSI (Shift_JIS) in Notepad, not UTF-8.
rem   - %~dp0 = the folder of this file (ends with "\").
rem
rem  ---- Examples (copy one, remove "rem ", and edit) -----------------
rem  Python installed with the installer:
rem   set "PYTHON_EXE=C:\Users\yourname\AppData\Local\Programs\Python\Python312\python.exe"
rem  Embeddable / portable Python (copied folder):
rem   set "PYTHON_EXE=D:\tools\python_embeded\python.exe"
rem  Python folder placed next to this file:
rem   set "PYTHON_EXE=%~dp0python\python.exe"
rem
rem  JDK 8 (zip copied to a folder):
rem   set "JDK_DIR=D:\tools\jdk8"
rem  JDK installed with the installer:
rem   set "JDK_DIR=C:\Program Files\Java\jdk1.8.0_301"
rem   set "JDK_DIR=C:\Program Files\Eclipse Adoptium\jdk-17.0.12.7-hotspot"
rem  JDK folder placed next to this file:
rem   set "JDK_DIR=%~dp0jdk8"
rem
rem  Check: run test\test_all.bat -> "RESULT: all 4 tests PASSED"
rem ==================================================================

rem ---- Sample settings: change these two lines for your PC ----------
set "PYTHON_EXE=C:\tools\python\python.exe"
set "JDK_DIR=C:\tools\jdk8"
