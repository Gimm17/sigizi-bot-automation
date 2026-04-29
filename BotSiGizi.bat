@echo off
title Bot SiGizi - Input Data KIA
echo ================================================
echo   Bot SiGizi GUI - Menjalankan...
echo ================================================
cd /d "%~dp0"
python bot_sigizi_gui.py
if errorlevel 1 (
    echo.
    echo [ERROR] Gagal menjalankan. Pastikan Python terinstall.
    echo Coba install dependensi: pip install customtkinter openpyxl playwright
    pause
)
