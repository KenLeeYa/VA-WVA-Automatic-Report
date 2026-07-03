@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
    set "PYTHON_CMD=py -3"
) else (
    where python >nul 2>nul
    if not %errorlevel%==0 (
        echo [ERROR] Python 3 was not found.
        echo Please install Python 3.10 or later and enable Add Python to PATH.
        pause
        exit /b 1
    )
    set "PYTHON_CMD=python"
)

echo [1/2] Upgrading pip...
%PYTHON_CMD% -m pip install --upgrade pip
if errorlevel 1 goto :failed

echo [2/2] Installing requirements...
%PYTHON_CMD% -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 goto :failed

echo.
echo Requirements installed successfully.
pause
exit /b 0

:failed
echo.
echo [ERROR] Requirements installation failed.
echo Review the messages above and confirm Internet access and Python settings.
pause
exit /b 1
