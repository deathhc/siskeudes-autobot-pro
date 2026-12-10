@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Menjalankan Bot Auto-Cetak Kuitansi Siskeudes 2026...
start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0print_gui.py"
