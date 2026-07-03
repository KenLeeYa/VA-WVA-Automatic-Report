@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" main.py validate --setting Projects\Conf\ProjectSetting.xlsx
) else (
  py -3 main.py validate --setting Projects\Conf\ProjectSetting.xlsx 2>nul || python main.py validate --setting Projects\Conf\ProjectSetting.xlsx
)
pause
