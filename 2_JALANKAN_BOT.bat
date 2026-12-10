@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Menjalankan Bot Auto-Input Siskeudes 2026...
start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0bot_gui.py"
