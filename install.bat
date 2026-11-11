@echo off
chcp 65001 >nul
echo.
echo ══════════════════════════════════════════════════════
echo   HE THONG QUAN LY HO SO KHCN - HUIT
echo   Cai dat tu dong
echo ══════════════════════════════════════════════════════
echo.

:: Kiem tra Python
echo [1/4] Kiem tra Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo.
    echo   [LOI] Khong tim thay Python!
    echo   Vui long cai dat Python 3.10+ tai: https://www.python.org/downloads/
    echo   Luu y: chon "Add Python to PATH" khi cai dat.
    echo.
    pause
    exit /b 1
)
python --version
echo.

:: Tao moi truong ao
if exist venv (
    echo [2/4] Moi truong ao da ton tai, bo qua...
) else (
    echo [2/4] Tao moi truong ao...
    python -m venv venv
    if errorlevel 1 (
        echo   [LOI] Khong tao duoc moi truong ao!
        pause
        exit /b 1
    )
)
echo.

:: Cai thu vien
echo [3/4] Cai dat thu vien (co the mat vai phut)...
call venv\Scripts\activate.bat
pip install -r requirements.txt --quiet
if errorlevel 1 (
    echo.
    echo   [LOI] Cai thu vien that bai!
    echo   Thu lai: pip install -r requirements.txt --timeout 120
    pause
    exit /b 1
)
echo   Hoan tat cai dat thu vien.
echo.

:: Kiem tra CSDL
echo [4/4] Kiem tra co so du lieu...
if exist khcn_system.db (
    echo   CSDL da co san (khcn_system.db).
) else (
    echo   Khoi tao CSDL moi voi du lieu mau...
    python -c "from database import init_db; init_db()"
)
echo.

echo ══════════════════════════════════════════════════════
echo   CAI DAT HOAN TAT!
echo.
echo   De chay chuong trinh:  run.bat
echo   Truy cap:              http://127.0.0.1:5000
echo.
echo   Tai khoan demo:
echo     Admin   -  admin@uni.edu.vn   /  Admin@123
echo     Can bo  -  canbo@uni.edu.vn   /  CanBo@123
echo     Tac gia -  tacgia@uni.edu.vn  /  TacGia@123
echo ══════════════════════════════════════════════════════
echo.
pause
