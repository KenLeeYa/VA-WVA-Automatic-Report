@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type VA
) else (
  py -3 main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type VA 2>nul || python main.py generate --setting Projects\Conf\ProjectSetting.xlsx --type VA
)
pause
