@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

set "PY=py -3"
%PY% --version >nul 2>&1 || set "PY=python"

%PY% main.py validate --setting "Projects\Conf\ProjectSetting.xlsx"
if errorlevel 1 goto :fail

%PY% main.py generate --setting "Projects\Conf\ProjectSetting.xlsx" --type AUTO
if errorlevel 1 goto :fail

echo.
echo [完成] VA / WVA 報告已產製，請至 Projects\Output 查看。
pause
exit /b 0

:fail
echo.
echo [失敗] 報告產製失敗，請查看上方錯誤訊息。
pause
exit /b 1
