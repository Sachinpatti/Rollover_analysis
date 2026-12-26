@echo off
setlocal
cd /d "%~dp0"

echo =========================================
echo Fetching latest changes from GitHub...
echo =========================================
git pull

echo.
echo =========================================
echo Setting up Python environment...
echo =========================================
IF NOT EXIST "rollover_env\Scripts\activate.bat" (
    echo Creating virtual environment...
    python -m venv rollover_env
)

set "PYTHON=%~dp0rollover_env\Scripts\python.exe"

IF NOT EXIST "%PYTHON%" (
    echo Failed to create or find the virtual environment Python.
    pause
    exit /b 1
)

echo.
echo =========================================
echo Checking requirements...
echo =========================================
IF EXIST "requirements.txt" (
    "%PYTHON%" -m pip install --upgrade pip
    IF ERRORLEVEL 1 (
        echo Failed to update pip.
        pause
        exit /b 1
    )
    "%PYTHON%" -m pip install -r requirements.txt
    IF ERRORLEVEL 1 (
        echo Failed to install requirements.
        pause
        exit /b 1
    )
) ELSE (
    echo requirements.txt not found, skipping installation...
)

echo.
echo =========================================
echo Running Rollover Report...
echo =========================================
"%PYTHON%" generate_report.py
IF ERRORLEVEL 1 (
    echo Rollover report failed.
    pause
    exit /b 1
)

echo.
echo =========================================
echo Done! Press any key to exit.
echo =========================================
pause
