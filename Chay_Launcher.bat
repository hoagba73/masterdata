@echo off
chcp 65001 >nul
title I Love Data - Master Data Toolkit
echo ========================================================
echo        I LOVE DATA - MASTER DATA MANAGEMENT TOOLKIT
echo ========================================================
echo.
python --version >nul 2>&1
if errorlevel 1 (
    echo [LOI] Khong tim thay Python tren may tinh nay!
    echo Vui long cai dat Python tu python.org.
    pause
    exit /b
)

echo [1/2] Dang kiem tra thu vien...
pip install -q PySide6 pyqt-fluent-widgets openpyxl >nul 2>&1

echo [2/2] Dang khoi dong I Love Data Launcher...
python -m launcher.main

if errorlevel 1 (
    echo.
    echo [LOI] Co loi xay ra. Vui long kiem tra lai.
    pause
)
