@echo off
echo =========================================
echo   TSP Project Analytics Dashboard
echo =========================================
echo.

REM Move to project directory
cd /d %~dp0

echo Creating virtual environment...
python -m venv venv

echo Activating virtual environment...
call venv\Scripts\activate

echo Upgrading pip...
python -m pip install --upgrade pip

echo Installing required packages...
pip install dash pandas plotly openpyxl numpy

echo.
echo Starting dashboard...
python app.py

echo.
echo Dashboard stopped.
pause
