@echo off
chcp 65001 >nul
title Unduh Detail Transfer ke Excel
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel%==0 (
    python "unduh-detail-transfer.py" %*
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py -3 "unduh-detail-transfer.py" %*
    ) else (
        echo.
        echo Python tidak ditemukan di komputer ini.
        echo.
        echo Pasang Python dari https://www.python.org/downloads/
        echo lalu jalankan: pip install openpyxl
        echo.
    )
)

echo.
pause
