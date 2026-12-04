@echo off
chcp 65001 >nul
echo.
echo   Khoi chay He thong Quan ly Ho so KHCN...
echo.

:: Kiem tra moi truong ao
if not exist venv (
    echo   [LOI] Chua cai dat! Vui long chay install.bat truoc.
    pause
    exit /b 1
)

:: Kich hoat va chay
call venv\Scripts\activate.bat
echo   Dang khoi dong server...
echo   Truy cap: http://127.0.0.1:5000
echo   Nhan Ctrl+C de dung server.
echo.
python app.py
