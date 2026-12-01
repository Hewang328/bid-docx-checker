@echo off
setlocal

if "%~1"=="" goto noarg

set "SCRIPT=%~dp0bid-docx-checker.py"
set "PYEXE="
set "PYARG="

rem Pick the first registered Python that actually has pywin32 available.
for %%V in (3.10 3.11 3.12 3.13 3.14) do (
    if not defined PYEXE (
        py -%%V -c "import pywintypes, win32com.client" >nul 2>nul
        if not errorlevel 1 (
            set "PYEXE=py"
            set "PYARG=-%%V"
        )
    )
)

if not defined PYEXE (
    py -c "import pywintypes, win32com.client" >nul 2>nul
    if not errorlevel 1 (
        set "PYEXE=py"
        set "PYARG="
    )
)

if not defined PYEXE (
    python -c "import pywintypes, win32com.client" >nul 2>nul
    if not errorlevel 1 (
        set "PYEXE=python"
        set "PYARG="
    )
)

if not defined PYEXE goto nopywin32

echo Using Python: %PYEXE% %PYARG%
echo.
"%PYEXE%" %PYARG% "%SCRIPT%" "%~1"
echo.
pause
exit /b %errorlevel%

:nopywin32
echo No Python installation with the pywin32 package was found.
echo.
echo Install it with:
echo     py -m pip install pywin32
echo.
echo If you have several Python versions, install it into the one you use, e.g.:
echo     py -3.14 -m pip install pywin32
echo.
pause
exit /b 1

:noarg
echo Drag a .docx file onto this bat to scan it.
pause
