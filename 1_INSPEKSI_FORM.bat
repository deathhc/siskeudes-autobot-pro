@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Memulai inspeksi struktur UI Siskeudes (read-only)...
echo Pastikan jendela Siskeudes sudah tampil di form target (tidak di-minimize).
echo.
"%~dp0.venv\Scripts\python.exe" "%~dp0inspect_ui.py"
echo.
pause
