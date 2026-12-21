@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=D:\coding\dailywork\NuoChat\.venv\Scripts\python.exe"
if not exist "%PY%" set "PY=python"
echo Building exe...
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "微信聊天记录导出" --icon app.ico ^
  --exclude-module PySide6.QtWebEngineCore --exclude-module PySide6.QtWebEngineWidgets ^
  --exclude-module PySide6.Qt3DCore --exclude-module PySide6.QtMultimedia ^
  --add-data "wx_group_export.py;." --add-data "app.ico;." gui_app.py
echo.
echo Done: dist\微信聊天记录导出.exe
pause
