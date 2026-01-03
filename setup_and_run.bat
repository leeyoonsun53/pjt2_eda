@echo off
echo ============================================
echo Olist Dataset EDA Analysis Setup
echo ============================================

REM Check if venv exists
if not exist "venv" (
    echo Creating virtual environment...
    python -m venv venv
)

REM Activate venv and install requirements
echo Installing dependencies...
call venv\Scripts\activate.bat
pip install -r requirements.txt

REM Run the analysis
echo.
echo Running EDA analysis and PPT generation...
python run_all.py

echo.
echo Done! Check the output folder for results.
pause
