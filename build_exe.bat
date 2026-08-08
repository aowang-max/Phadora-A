@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
set "ROOT=%CD%"
set "VENV=%ROOT%\.phadora_a_build_venv"
set "PY=%VENV%\Scripts\python.exe"
set "SOURCE=%ROOT%\PhadoraA_v1_35.py"
set "PLUGIN=%ROOT%\coordination_refine_plugin.py"
set "CORE=%ROOT%\core.py"
set "RECT=%ROOT%\rectification.py"
set "EXCELMATCH=%ROOT%\excel_coordinate_match_plugin.py"
set "ICON=%ROOT%\phadora_a_phd_logo.ico"
set "LOGO=%ROOT%\phadora_a_phd_logo.png"
set "LOGO64=%ROOT%\phadora_a_phd_logo_64.png"
set "LOGO128=%ROOT%\phadora_a_phd_logo_128.png"
set "LOGO48=%ROOT%\phadora_a_phd_logo_48.png"

echo ================================================================
echo Phadora-A v1.35 - Compact UI + Coordinate Refine + Excel Match Plugin Build
echo ================================================================
echo.

for %%F in ("%SOURCE%" "%PLUGIN%" "%CORE%" "%RECT%" "%EXCELMATCH%" "%ICON%" "%LOGO%" "%LOGO128%" "%LOGO64%" "%LOGO48%") do (
  if not exist %%~F (
    echo ERROR: Required file not found:
    echo %%~F
    goto :fail
  )
)

echo [1/5] Creating a clean local virtual environment...
if exist "%VENV%" rmdir /s /q "%VENV%"
py -3 -m venv "%VENV%"
if errorlevel 1 goto :fail

echo [2/5] Installing runtime and build dependencies...
"%PY%" -m pip install --upgrade pip
if errorlevel 1 goto :fail
"%PY%" -m pip install -r "%ROOT%\requirements_phadora_a_qtcoord_2k.txt"
if errorlevel 1 goto :fail

echo [3/5] Removing old build output...
if exist "%ROOT%\build" rmdir /s /q "%ROOT%\build"
if exist "%ROOT%\dist" rmdir /s /q "%ROOT%\dist"
if exist "%ROOT%\Phadora-A.spec" del /q "%ROOT%\Phadora-A.spec"

echo [4/5] Packaging Phadora-A.exe...
"%PY%" -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name "Phadora-A" ^
  --icon "%ICON%" ^
  --add-data "%LOGO%;." ^
  --add-data "%LOGO128%;." ^
  --add-data "%LOGO64%;." ^
  --add-data "%LOGO48%;." ^
  --add-data "%ICON%;." ^
  --hidden-import coordination_refine_plugin ^
  --hidden-import excel_coordinate_match_plugin ^
  --hidden-import core ^
  --hidden-import rectification ^
  --hidden-import cv2 ^
  --hidden-import PySide6.QtCore ^
  --hidden-import PySide6.QtGui ^
  --hidden-import PySide6.QtWidgets ^
  --hidden-import matplotlib.backends.backend_qtagg ^
  --exclude-module PyQt5 ^
  --exclude-module PyQt6 ^
  --exclude-module PySide2 ^
  --exclude-module IPython ^
  --exclude-module jupyter ^
  --exclude-module notebook ^
  --exclude-module sklearn ^
  --exclude-module torch ^
  --exclude-module tensorflow ^
  --distpath "%ROOT%\dist" ^
  --workpath "%ROOT%\build" ^
  --specpath "%ROOT%" ^
  "%SOURCE%"
if errorlevel 1 goto :fail

echo [5/5] Build completed successfully.
echo.
echo EXE location:
echo "%ROOT%\dist\Phadora-A.exe"
echo.
pause
exit /b 0

:fail
echo.
echo ================================================================
echo Build failed. Review the error messages above.
echo ================================================================
pause
exit /b 1
