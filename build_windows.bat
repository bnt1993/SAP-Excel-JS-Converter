@echo off
cd /d "%~dp0"
py -m pip install -r requirements.txt pyinstaller
py -m PyInstaller --noconfirm --clean --onefile --windowed --name "SAP-Excel-JS-Converter" --collect-submodules openpyxl --hidden-import pystray._win32 main.py
if errorlevel 1 pause
