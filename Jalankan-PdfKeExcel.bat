@echo off
chcp 65001 >nul
title PDF ke Excel - server lokal
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel%==0 (
    python "jalankan-lokal.py" --page "PdfKeExcel.html" %*
) else (
    where py >nul 2>nul
    if %errorlevel%==0 (
        py -3 "jalankan-lokal.py" --page "PdfKeExcel.html" %*
    ) else (
        echo.
        echo Python tidak ditemukan di komputer ini.
        echo.
        echo Pasang Python dari https://www.python.org/downloads/
        echo lalu jalankan: pip install easyocr
        echo.
    )
)

echo.
pause
