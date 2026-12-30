@echo off
cd /d "%~dp0"
if not exist .venv-win\Scripts\python.exe (
  echo Run install.bat first.
  pause
  exit /b 1
)
.venv-win\Scripts\python app.py
pause
