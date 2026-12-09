@echo off
chcp 65001 >nul
title Chay Thu Nhanh RinPDF Pro v5.3.0 (1-Click Test)
cd /d "%~dp0"

echo ============================================================================
echo   CHAY THU NHANH RINPDF PRO v5.3.0 ^(TU KIEM THU ^& MO UNG DUNG^)
echo ============================================================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [LOI] Chua tim thay Python tren may. Hay cai Python 3.10+ tu python.org!
    pause
    exit /b 1
)

echo [1/3] Kiem tra cu phap ^& thu vien can thiet...
python -W error::SyntaxWarning -m py_compile src\rinpdf_app.py
if %errorlevel% neq 0 (
    echo [LOI] Kiem tra cu phap that bai!
    pause
    exit /b 1
)
python -c "import flask, pymupdf, PIL" >nul 2>nul
if %errorlevel% neq 0 (
    echo   Dang cai dat thu vien can thiet...
    python -m pip install --prefer-binary -r requirements.txt
)

echo [2/3] Chay tu kiem thu he thong ^(--selftest^)...
python src\rinpdf_app.py --selftest
if %errorlevel% neq 0 (
    echo [LOI] Tu kiem thu that bai!
    pause
    exit /b 1
)

echo [3/3] Dang khoi chay RinPDF Pro v5.3.0...
start "" pythonw src\rinpdf_app.py
if %errorlevel% neq 0 (
    python src\rinpdf_app.py
)
exit /b 0
