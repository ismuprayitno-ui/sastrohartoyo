@echo off
chcp 65001 >nul
title Rekap Wuling V2 - server lokal
cd /d "%~dp0"

where python >nul 2>nul
if not errorlevel 1 (
    python "jalankan-lokal.py" --page RekapWuling-V2.html
    goto :selesai
)

where py >nul 2>nul
if not errorlevel 1 (
    py -3 "jalankan-lokal.py" --page RekapWuling-V2.html
    goto :selesai
)

echo.
echo Python tidak ditemukan di komputer ini.
echo Pasang Python dari https://www.python.org/downloads/
echo.
pause

:selesai
