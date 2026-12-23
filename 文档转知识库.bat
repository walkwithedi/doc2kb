@echo off
rem doc2kb: double-click entry of the browser interface on Windows, for when .pyw files
rem do not open with Python. Uses the Python of the Windows package (win-python) when
rem it is there; otherwise finds Python 3.8 or later (py launcher, then python on PATH),
rem starts doc2kb_web.py with pythonw and closes this window.
setlocal
set "HERE=%~dp0"
if not exist "%HERE%doc2kb_web.py" goto missing
if exist "%HERE%win-python\pythonw.exe" (
  start "" "%HERE%win-python\pythonw.exe" "%HERE%doc2kb_web.py"
  exit /b 0
)
call :start py -3
if not errorlevel 1 exit /b 0
call :start python
if not errorlevel 1 exit /b 0
title doc2kb
echo Python 3.8 or later was not found.
echo Use the release zip whose name ends with -windows.zip, which brings its own Python, or
echo install it from python.org with "Add python.exe to PATH" ticked, then double-click this file again.
pause
exit /b 1

:missing
title doc2kb
echo doc2kb_web.py was not found next to this file.
echo Keep this file in the doc2kb folder; put a shortcut to it elsewhere instead of a copy.
pause
exit /b 1

:start
%* -c "import sys; sys.exit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>nul
if errorlevel 1 exit /b 1
set "PW="
for /f "usebackq delims=" %%i in (`%* -c "import os, sys; print(os.path.join(os.path.dirname(sys.executable), 'pythonw.exe'))"`) do set "PW=%%i"
if defined PW if exist "%PW%" (
  start "" "%PW%" "%HERE%doc2kb_web.py"
  exit /b 0
)
start "" /min %* "%HERE%doc2kb_web.py"
exit /b 0
