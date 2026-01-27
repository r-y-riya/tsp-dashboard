@REM @echo off
@REM echo =========================================
@REM echo   TSP Project Analytics Dashboard
@REM echo =========================================
@REM echo.

@REM REM Move to project directory
@REM cd /d %~dp0

@REM echo Creating virtual environment...
@REM python -m venv venv

@REM echo Activating virtual environment...
@REM call venv\Scripts\activate

@REM echo Upgrading pip...
@REM python -m pip install --upgrade pip

@REM echo Installing required packages...
@REM pip install dash pandas plotly openpyxl numpy

@REM echo.
@REM echo Starting dashboard...
@REM python app.py

@REM echo.
@REM echo Dashboard stopped.
@REM pause
@echo off
echo =========================================
echo   Project Analytics Dashboard
echo =========================================
echo.

REM Move to the directory where this .bat file is located
cd /d %~dp0

REM Check if virtual environment exists
if not exist venv (
    echo Creating virtual environment...
    python -m venv venv
)

echo Activating virtual environment...
call venv\Scripts\activate

echo Upgrading pip...
python -m pip install --upgrade pip

echo Installing required packages...
pip install dash pandas plotly openpyxl numpy

echo.
echo Starting Dashboard...
python app.py

echo.
echo Dashboard stopped.
pause
