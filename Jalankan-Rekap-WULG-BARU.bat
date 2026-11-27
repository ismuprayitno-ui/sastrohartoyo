@echo off
chcp 65001 >nul
title Rekap Wuling - server lokal
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel%==0 (
    python "jalankan-lokal.py" --page "RekapWuling-BARU.html" %*
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py -3 "jalankan-lokal.py" --page "RekapWuling-BARU.html" %*
    ) else (
        echo.
        echo Python tidak ditemukan di komputer ini.
        echo.
        echo Alternatif: upload RekapWuling-BARU.html, Lampiran-V3.html,
        echo dan folder js ke server, lalu buka
        echo http://13.67.47.76/bbn/tagihan/RekapWuling-BARU.html
        echo.
    )
)

echo.
pause
