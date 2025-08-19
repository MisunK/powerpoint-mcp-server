@echo off
REM PowerPoint MCP Server Setup Script for Windows

echo Setting up PowerPoint MCP Server...

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed. Please install Python 3.8 or higher.
    pause
    exit /b 1
)

echo ✓ Python detected

REM Create virtual environment
echo Creating virtual environment...
python -m venv venv

REM Activate virtual environment
echo Activating virtual environment...
call venv\Scripts\activate.bat

REM Install dependencies
echo Installing dependencies...
pip install -r requirements.txt

echo ✓ Setup complete!
echo.
echo To run the server:
echo 1. Activate the virtual environment:
echo    venv\Scripts\activate
echo 2. Run the server:
echo    python pptx_mcp_server.py --stdio
echo.
echo For Claude Desktop integration, see the README.md file.
pause
