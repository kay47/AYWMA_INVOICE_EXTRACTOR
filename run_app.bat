@echo off
REM AYWMA Invoice Extractor - Flask Application Launcher
REM This batch file starts the Flask application for the AYWMA Invoice Extractor

title AYWMA Invoice Extractor Server

echo ========================================
echo    AYWMA Invoice Extractor Server
echo ========================================
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python is not installed or not in PATH
    echo Please install Python and try again.
    echo.
    pause
    exit /b 1
)

echo Python version:
python --version
echo.

REM Check if the Flask app file exists
if not exist "unified_flask_app.py" (
    echo ERROR: unified_flask_app.py not found
    echo Make sure you're running this batch file from the correct directory
    echo.
    pause
    exit /b 1
)

REM Create necessary directories
if not exist "uploads" mkdir uploads
if not exist "downloads" mkdir downloads
if not exist "templates" mkdir templates
if not exist "static\images" mkdir static\images

echo Directories created/verified:
echo - uploads/
echo - downloads/
echo - templates/
echo - static/images/
echo.

REM Check for required dependencies
echo Checking Python dependencies...
python -c "import flask" >nul 2>&1
if errorlevel 1 (
    echo WARNING: Flask not found. Installing required packages...
    pip install flask werkzeug
    if errorlevel 1 (
        echo ERROR: Failed to install Flask
        echo Please install manually: pip install flask werkzeug
        pause
        exit /b 1
    )
)

python -c "import fitz" >nul 2>&1
if errorlevel 1 (
    echo WARNING: PyMuPDF not found. Installing...
    pip install pymupdf
)

python -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo WARNING: openpyxl not found. Installing...
    pip install openpyxl
)

echo Dependencies checked.
echo.

REM Set environment variables
set FLASK_APP=unified_flask_app.py
set FLASK_ENV=development
set FLASK_DEBUG=1

echo Starting Flask application...
echo.
echo The application will open automatically in your default browser.
echo Server will be running at: http://127.0.0.1:5000/
echo.
echo Property Tax Extractor: http://127.0.0.1:5000/
echo BOP Invoice Extractor:  http://127.0.0.1:5000/bop
echo.
echo Press Ctrl+C to stop the server
echo ========================================
echo.

REM Start the Flask application
python unified_flask_app.py

REM If the application exits, show a message
echo.
echo ========================================
echo Flask application has stopped.
echo ========================================
pause