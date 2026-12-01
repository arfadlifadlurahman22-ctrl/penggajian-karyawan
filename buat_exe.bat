@echo off
title Membuat AplikasiPenggajian.exe
cd /d "%~dp0"

echo [1/3] Memasang library yang dibutuhkan...
python -m pip install pyinstaller mysql-connector-python openpyxl reportlab
if errorlevel 1 goto gagal

echo.
echo [2/3] Membuat file exe (tunggu 1-3 menit)...
python -m PyInstaller --onefile --noconsole --name AplikasiPenggajian --collect-all mysql.connector app.py
if errorlevel 1 goto gagal

echo.
echo [3/3] SELESAI!
echo File ada di: %~dp0dist\AplikasiPenggajian.exe
explorer "%~dp0dist"
pause
exit /b 0

:gagal
echo.
echo GAGAL. Pastikan Python sudah terinstall (centang Add Python to PATH)
echo dan file app.py berada di folder yang sama dengan file ini.
pause
exit /b 1
