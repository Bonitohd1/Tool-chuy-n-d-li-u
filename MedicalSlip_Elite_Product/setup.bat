@echo off
setlocal
title Medical Slip Elite V1.0 - Installer
color 0B

echo ======================================================
echo    MEDICAL SLIP ELITE V1.0 - HE THONG AI Y TE
echo ======================================================
echo.
echo [STEP 1/3] Kiem tra moi truong Python...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [!] LOI: Python chua duoc cai dat. 
    echo Vui long cai Python tai python.org va thu lai.
    pause
    exit
)

echo [STEP 2/3] Dang cai dat cac "Vu khi" AI...
echo (Vui long doi trong giay lat, dang tai pdfplumber, streamlit, easyocr...)
pip install streamlit pandas pdfplumber openpyxl watchdog easyocr google-generativeai qrcode >nul

echo [STEP 3/3] Dang khoi tao cau hinh he thong...
timeout /t 2 >nul

echo.
echo ======================================================
echo    CHUC MUNG! CAI DAT THANH CONG.
echo    DANG KHOI CHAY SIÊU UNG DUNG...
echo ======================================================
echo.
streamlit run app.py
pause
