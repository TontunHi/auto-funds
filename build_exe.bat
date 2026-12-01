@echo off
REM Build the single-file exe: dist\KTB-AutoFunds.exe
REM Before building a release: bump __version__ in version.py.
cd /d "%~dp0"
python -m pip install --quiet pyinstaller || exit /b 1
python -m PyInstaller --noconfirm --clean --onefile --name KTB-AutoFunds ^
  --icon assets\app.ico ^
  --add-data "assets;assets" ^
  --add-data "web_ui;web_ui" ^
  --collect-all playwright ^
  --collect-submodules uvicorn ^
  web_app.py || exit /b 1
echo.
echo Built: %~dp0dist\KTB-AutoFunds.exe
echo Upload that file to a new GitHub Release whose tag matches version.py (e.g. v1.0.1).
