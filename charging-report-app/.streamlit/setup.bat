@echo off
rem Creates the virtual environment (.venv) and installs the libraries into it. Run once.
cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY ( where python >nul 2>nul && set "PY=python" )
if not defined PY (
    echo Python was not found. Install Python 3.10 or newer from https://www.python.org/downloads/
    echo and tick "Add python.exe to PATH" during installation, then run this file again.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment in .venv ...
    %PY% -m venv .venv
    if errorlevel 1 ( echo Could not create the virtual environment. & pause & exit /b 1 )
)

echo Installing libraries into the virtual environment ...
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 ( echo Installing the libraries failed. Check the internet connection and try again. & pause & exit /b 1 )

echo.
echo Setup complete. Double-click run_app.bat to start the app.
pause
