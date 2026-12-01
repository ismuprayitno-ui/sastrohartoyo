@echo off
chcp 65001 >nul
title Tabel dari Link ke Excel - server lokal
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel%==0 (
    python "jalankan-lokal.py" --page "LinkKeExcel.html" %*
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py -3 "jalankan-lokal.py" --page "LinkKeExcel.html" %*
    ) else (
        echo.
        echo Python tidak ditemukan di komputer ini.
        echo.
        echo Pasang Python dari https://www.python.org/downloads/
        echo.
    )
)

echo.
pause
