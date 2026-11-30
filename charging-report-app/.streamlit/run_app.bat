@echo off
rem Starts the web app using the libraries in .venv. Run setup.bat first.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
    echo The virtual environment was not found. Run setup.bat first.
    pause
    exit /b 1
)
".venv\Scripts\python.exe" -m streamlit run app.py
pause
