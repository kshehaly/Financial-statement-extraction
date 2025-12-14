@echo off
echo Setting up Financial Statement Analyzer...
echo.

REM Check if venv exists, if not create it
if not exist "venv\" (
    echo Creating virtual environment...
    python -m venv venv
    if errorlevel 1 (
        echo Error: Failed to create virtual environment.
        echo Make sure Python is installed and in your PATH.
        pause
        exit /b 1
    )
)

echo Installing required packages...
.\venv\Scripts\python.exe -m pip install --upgrade pip
.\venv\Scripts\python.exe -m pip install -r requirements.txt

if errorlevel 1 (
    echo.
    echo Error: Failed to install packages.
    pause
    exit /b 1
)

echo.
echo Installation complete!
echo.
echo Next steps:
echo 1. Copy config_example.txt to config.txt
echo 2. Edit config.txt and add your OpenAI API key
echo 3. Place your documents in the Files\ folder
echo 4. Run: run_analyzer.bat
echo.
pause
