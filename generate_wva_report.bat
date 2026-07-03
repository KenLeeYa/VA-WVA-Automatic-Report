@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type WVA
) else (
  py -3 main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type WVA 2>nul || python main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type WVA
)
pause
