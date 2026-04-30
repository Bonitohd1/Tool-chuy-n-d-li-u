@echo off
title CEO - MAY TAO KEY BAN QUYEN
color 0a
echo ======================================================
echo    HE THONG SINH MA BAN QUYEN - MEDICAL SLIP ELITE
echo ======================================================
echo.
python CEO_KeyGenerator.py
if %errorlevel% neq 0 (
    echo [!] Loi: May ban chua cai Python hoac file CEO_KeyGenerator.py bi loi.
    pause
)
pause
