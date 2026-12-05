@echo off
cd /d "%~dp0.."
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Khong tim thay Python trong PATH.
    echo Hay cai Python 3.10 tro len va thu lai.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    if errorlevel 1 (
        echo ERROR: Khong tao duoc moi truong .venv.
        pause
        exit /b 1
    )
)

call ".venv\Scripts\activate.bat"
if errorlevel 1 exit /b 1

python -m pip install -r requirements.txt
if errorlevel 1 (
    echo ERROR: Khong cai dat duoc thu vien.
    pause
    exit /b 1
)

echo.
echo Da cai dat thu vien trong moi truong .venv.
echo De mo ung dung, bam duoi scripts\chay_ung_dung.bat.
pause
