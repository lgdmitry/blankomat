@echo off
cd /d "%~dp0"
where py >nul 2>nul && (set PY=py -3) || (set PY=python)
%PY% -m venv .venv-win || goto fail
.venv-win\Scripts\python -m pip install -r requirements.txt || goto fail
echo.
echo Done. Now run start.bat
pause
exit /b 0
:fail
echo.
echo Installation failed. Check that Python is installed, see README.md
pause
exit /b 1
