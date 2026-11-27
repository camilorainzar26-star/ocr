@echo off
cd /d "%~dp0"
where python >nul 2>&1
if errorlevel 1 (
    echo Python was not found. Install Python from python.org, then run this again.
    echo.
    pause
    exit /b 1
)
echo Reading PDFs from the input folder.
echo Writing editable PDFs to the output folder.
echo.
python "%~dp0pdf_to_pdf.py"
echo.
pause
exit /b %ERRORLEVEL%
