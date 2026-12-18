@echo off
rem Builds "dist\MN Production Database.exe" - double-click this file on a Windows PC.
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo Python 3.10 or newer is required. Install it from https://www.python.org/downloads/
  echo and tick "Add python.exe to PATH" during setup. Then run this file again.
  pause & exit /b 1
)
if not exist .venv python -m venv .venv
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt
if errorlevel 1 ( echo Installing the packages failed - check the internet connection. & pause & exit /b 1 )
pyinstaller --noconfirm --clean --onefile --noconsole --name "MN Production Database" --icon assets\app.ico --add-data "ui;ui" --add-data "assets;assets" --add-data "seed;seed" --collect-submodules pystray --hidden-import pystray._win32 main.py
if errorlevel 1 ( echo Build failed. & pause & exit /b 1 )
echo.
echo Done:  dist\MN Production Database.exe
pause
