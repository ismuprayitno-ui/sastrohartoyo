@echo off
chcp 65001 >nul
title Tagihan BBN - server lokal
cd /d "%~dp0"

set "PILIH=%~1"
set "INV=%~2"

if "%PILIH%"=="" (
    echo Pilih jenis tagihan:
    echo   1. Wuling
    echo   2. Hyundai
    echo   3. BYD
    echo   4. Farizon
    echo   5. Surat Jalan ^(SJ^)
    echo   6. Rekom
    set /p "PILIH=Pilihan [1-6]: "
)

if "%PILIH%"=="1" goto wuling
if "%PILIH%"=="2" goto hyundai
if "%PILIH%"=="3" goto byd
if "%PILIH%"=="4" goto farizon
if "%PILIH%"=="5" goto sj
if "%PILIH%"=="6" goto rekom

echo Pilihan tidak dikenal: %PILIH%
pause
exit /b 1

:wuling
set "HALAMAN=proses/v-tagihan-wuling-V1.html"
set "LABEL=Wuling"
set "PARAM=inv"
goto tanya

:hyundai
set "HALAMAN=proses/v-tagihan-hyundai-V1.html"
set "LABEL=Hyundai"
set "PARAM=inv"
goto tanya

:byd
set "HALAMAN=proses/v-tagihan-byd-V1.html"
set "LABEL=BYD"
set "PARAM=inv"
goto tanya

:farizon
set "HALAMAN=proses/v-tagihan-farizon-V1.html"
set "LABEL=Farizon"
set "PARAM=inv"
goto tanya

:sj
set "HALAMAN=proses/view-tagihan-sj.html"
set "LABEL=Surat Jalan"
set "PARAM=inv"
goto tanya

:rekom
set "HALAMAN=proses/v-tagihan-rekom.html"
set "LABEL=Rekom"
set "PARAM=batch"
goto tanya

:tanya
if "%INV%"=="" set /p "INV=Masukkan No. Tagihan %LABEL%: "
if "%INV%"=="" (
    echo No. Tagihan belum diisi.
    pause
    exit /b 1
)

set "BUKA=/bbn/tagihan/%HALAMAN%?%PARAM%=%INV%"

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
