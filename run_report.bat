@echo off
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

echo Activating virtual environment...
call rollover_env\Scripts\activate.bat

echo.
echo =========================================
echo Checking requirements...
echo =========================================
IF EXIST "requirements.txt" (
    pip install -r requirements.txt
) ELSE (
    echo requirements.txt not found, skipping installation...
)

echo.
echo =========================================
echo Running Rollover Report...
echo =========================================
python generate_report.py

echo.
echo =========================================
echo Done! Press any key to exit.
echo =========================================
pause
