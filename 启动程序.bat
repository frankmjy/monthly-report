@echo off
setlocal

cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo Python was not found in PATH.
    echo Install Python 3 and make sure the "python" command works.
    pause
    exit /b 1
)

echo ==========================================
echo Starting app from: %cd%
echo Command: python launcher.py
echo ==========================================
echo.

python launcher.py
set "EXIT_CODE=%ERRORLEVEL%"

if not "%EXIT_CODE%"=="0" (
    echo.
    echo Program exited with code %EXIT_CODE%.
    pause
)

exit /b %EXIT_CODE%