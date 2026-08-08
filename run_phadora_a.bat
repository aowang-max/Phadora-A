@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
  echo Creating local virtual environment...
  py -3 -m venv ".venv"
  if errorlevel 1 goto :fail
)

echo Installing/updating dependencies...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto :fail
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto :fail

echo Launching Phadora-A v1.35...
".venv\Scripts\python.exe" "PhadoraA_v1_35.py"
goto :done

:fail
echo.
echo Launch failed. Please check the error message above.
pause
exit /b 1

:done
endlocal
