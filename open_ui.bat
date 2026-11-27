@echo off
cd /d "%~dp0"
where python >nul 2>&1
if errorlevel 1 (
    echo Python was not found. Install Python from python.org, then run this again.
    echo.
    pause
    exit /b 1
)
python "%~dp0convert_ui.py"
if errorlevel 1 pause
exit /b %ERRORLEVEL%
