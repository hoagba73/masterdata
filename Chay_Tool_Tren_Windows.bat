@echo off
title Cong Cu Tao Work Order Bao Duong
echo ========================================================
echo       CHUONG TRINH TAO DATA WORK ORDER EXCEL
echo ========================================================
echo.
python --version >nul 2>&1
if errorlevel 1 (
    echo [LOI] Khong tim thay Python tren may tinh nay!
    echo Vui long cai dat Python tu python.org va nho tich chon "Add Python to PATH".
    echo.
    pause
    exit /b
)

echo [1/2] Dang kiem tra thu vien openpyxl...
pip install openpyxl >nul 2>&1

echo [2/2] Dang khoi dong giao dien phan mem...
python -m scripts.generate_wo

if errorlevel 1 (
    echo.
    echo [LOI] Co loi xay ra trong qua trinh chay phan mem.
    pause
)
