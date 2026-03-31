@echo off
REM Incident Analysis Dashboard - Startup Script for Windows

echo ==========================================
echo Incident Data Analysis Dashboard
echo ==========================================
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed or not in PATH
    echo Please install Python 3.8 or higher
    pause
    exit /b 1
)

echo Python version:
python --version
echo.

REM Check if virtual environment exists
if not exist "venv\" (
    echo Creating virtual environment...
    python -m venv venv
    echo Virtual environment created!
    echo.
)

REM Activate virtual environment
echo Activating virtual environment...
call venv\Scripts\activate.bat

REM Install/upgrade dependencies
echo Installing dependencies...
python -m pip install --upgrade pip
pip install -r requirements.txt
echo.

REM Check for API key
if "%ANTHROPIC_API_KEY%"=="" (
    echo ==========================================
    echo WARNING: ANTHROPIC_API_KEY not set!
    echo ==========================================
    echo.
    echo The LLM features require an Anthropic API key.
    echo You can set it by running:
    echo   set ANTHROPIC_API_KEY=your_api_key_here
    echo.
    echo Get your API key from: https://console.anthropic.com/
    echo.
    pause
)

REM Create necessary directories
if not exist "uploads\" mkdir uploads
if not exist "templates\" mkdir templates

REM Check if templates/index.html exists
if not exist "templates\index.html" (
    echo Error: templates\index.html not found
    echo Please ensure all files are in the correct location
    pause
    exit /b 1
)

echo.
echo ==========================================
echo Starting Flask Application...
echo ==========================================
echo.
echo The dashboard will be available at:
echo   http://localhost:5000
echo.
echo Press Ctrl+C to stop the server
echo.

REM Start Flask app
python app.py

pause
