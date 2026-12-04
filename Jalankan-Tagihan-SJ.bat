@echo off
chcp 65001 >nul
title Tagihan SJ - server lokal
cd /d "%~dp0"

set "INV=%~1"
if "%INV%"=="" set /p "INV=Masukkan No. Tagihan (contoh INV-BYD_BSH-041226-970): "
if "%INV%"=="" set "INV=INV-BYD_BSH-041226-970"

set "HALAMAN=proses/view-tagihan-sj.html"
set "BUKA=/bbn/tagihan/proses/view-tagihan-sj.html?inv=%INV%"

where python >nul 2>nul
if not errorlevel 1 (
    python "jalankan-lokal.py" --page "%HALAMAN%" --open "%BUKA%"
    goto :selesai
)

where py >nul 2>nul
if not errorlevel 1 (
    py -3 "jalankan-lokal.py" --page "%HALAMAN%" --open "%BUKA%"
    goto :selesai
)

echo.
echo Python tidak ditemukan di komputer ini.
echo Pasang Python dari https://www.python.org/downloads/
echo.
pause

:selesai
