@echo off
echo ==========================================
echo    Starting PayrollPro...
echo ==========================================
cd /d "%~dp0"

echo Activating virtual environment...
call .\.venv\Scripts\activate.bat

python app.py
pause
