@echo off
REM Quick launcher for development testing
REM Runs the application from source without building

echo Starting Lottery Heat Map from source...
cd /d "%~dp0"
python src/main.py
if errorlevel 1 (
    echo.
    echo Error launching application.
    echo Make sure Python and dependencies are installed:
    echo   pip install -r requirements.txt
    pause
)