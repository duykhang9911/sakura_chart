@echo off
cd /d "%~dp0.."
REM Use the same .venv environment as scripts\chay_ung_dung.bat.
if not exist ".venv\Scripts\python.exe" (
    echo ERROR: Môi trường .venv chưa tồn tại.
    echo Hãy chạy scripts\INSTALL.bat trước.
    pause
    exit /b 1
)

call ".venv\Scripts\activate.bat"
if errorlevel 1 exit /b 1

python -m streamlit run app.py
