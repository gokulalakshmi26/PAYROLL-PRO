@echo off
echo ==========================================
echo    PayrollPro First Time Setup
echo ==========================================
cd /d "%~dp0"
echo Installing required packages...
pip install -r requirements.txt
echo.
echo Done! Now run START.bat to start the server.
pause
