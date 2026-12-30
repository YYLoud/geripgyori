@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
echo Starting PGY Geriatric Orientation Video Generator...
echo Keep this window open while using the web page.
echo.
python server.py %*
if errorlevel 1 (
    echo.
    echo Failed to start. Please run: pip install -r requirements.txt
    pause
)
