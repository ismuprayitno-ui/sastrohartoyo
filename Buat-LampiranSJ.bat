@echo off
chcp 65001 >nul
title Buat PDF + Excel Lampiran SJ
cd /d "%~dp0"

set "PY="
where python >nul 2>nul
if not errorlevel 1 set "PY=python"
where py >nul 2>nul
if not errorlevel 1 if not defined PY set "PY=py -3"

if not defined PY (
    echo.
    echo Python tidak ditemukan di komputer ini.
    echo Pasang Python dari https://www.python.org/downloads/
    echo lalu jalankan: pip install openpyxl reportlab
    echo.
    pause
    exit /b 1
)

if not "%~1"=="" (
    %PY% "lampiran_sj_ke_pdf_excel.py" %*
    goto :selesai
)

echo.
echo Tempel URL LampiranSJ atau tagihan_id, lalu tekan Enter.
echo Contoh: INV-BYD_BSH-110926-862
echo.
set "TARGET="
set /p "TARGET=URL / tagihan_id: "
if "%TARGET%"=="" (
    echo Tidak ada tagihan_id.
    pause
    exit /b 1
)
%PY% "lampiran_sj_ke_pdf_excel.py" "%TARGET%"

:selesai
echo.
pause
