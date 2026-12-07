@echo off
setlocal EnableExtensions DisableDelayedExpansion
title DVI Defect Trace Back - launcher

rem Opens the DVI Defect Trace Back window.
rem Keep this file in the same folder as defect_traceback_ui.py and defect_traceback.py.
rem On the first run it installs the required Python packages for the current Windows user.

set "APP_DIR=%~dp0"
set "APP=%APP_DIR%defect_traceback_ui.py"
set "PACKAGES=pandas openpyxl pillow oracledb"

if not exist "%APP%" goto :missing_app
if not exist "%APP_DIR%defect_traceback.py" goto :missing_app

set "PYEXE="
call :find_python py
if not defined PYEXE call :find_python python
if not defined PYEXE goto :no_python
echo Using Python: %PYEXE%

"%PYEXE%" -c "import tkinter; tkinter.Tcl()" >nul 2>&1 || goto :no_tkinter

"%PYEXE%" -c "import pandas, openpyxl, PIL, oracledb" >nul 2>&1 && goto :launch

echo.
echo Installing required Python packages (first run only): %PACKAGES%
echo This can take a few minutes.
echo.
set "USER_FLAG=--user"
"%PYEXE%" -c "import sys; sys.exit(sys.prefix != sys.base_prefix)" || set "USER_FLAG="
"%PYEXE%" -m pip install %USER_FLAG% --disable-pip-version-check %PACKAGES%
if errorlevel 1 goto :install_failed
"%PYEXE%" -c "import pandas, openpyxl, PIL, oracledb" || goto :install_failed

:launch
set "PYWEXE="
for %%D in ("%PYEXE%") do if exist "%%~dpDpythonw.exe" set "PYWEXE=%%~dpDpythonw.exe"
if not defined PYWEXE goto :launch_console
start "" "%PYWEXE%" "%APP%"
exit /b 0

:launch_console
start "DVI Defect Trace Back" "%PYEXE%" "%APP%"
exit /b 0

:find_python
for /f "delims=" %%P in ('%* -c "import sys; print(sys.executable) if sys.version_info >= (3, 10) else None" 2^>nul') do set "PYEXE=%%P"
exit /b 0

:missing_app
echo.
echo Cannot find defect_traceback_ui.py and defect_traceback.py in:
echo   %APP_DIR%
echo Keep this launcher in the same folder as both Python files.
goto :fail

:no_python
echo.
echo Python 3.10 or newer was not found.
echo Install Python from Software Center or https://www.python.org/downloads/windows/
echo and tick "Add python.exe to PATH" during setup, then run this launcher again.
goto :fail

:no_tkinter
echo.
echo Python was found at %PYEXE%,
echo but it does not include tkinter, which is needed for the window.
echo Reinstall Python with the "tcl/tk and IDLE" option enabled.
goto :fail

:install_failed
echo.
echo Package installation failed. Check the messages above.
echo If your network needs a proxy, ask IT, then run:
echo   "%PYEXE%" -m pip install %USER_FLAG% %PACKAGES%
goto :fail

:fail
echo.
pause
exit /b 1
