@echo off
setlocal

if "%~1"=="" goto noarg

where py >nul 2>nul
if not errorlevel 1 goto use_py

where python >nul 2>nul
if not errorlevel 1 goto use_python

echo Python not found.
pause
exit /b 1

:use_py
py "%~dp0bid-docx-checker.py" "%~1"
echo.
pause
exit /b %errorlevel%

:use_python
python "%~dp0bid-docx-checker.py" "%~1"
echo.
pause
exit /b %errorlevel%

:noarg
echo Drag a .docx file onto this bat to scan it.
pause
