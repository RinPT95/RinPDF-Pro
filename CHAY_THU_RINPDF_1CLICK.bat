@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Chay Thu Nhanh RinPDF Pro v5.5.0 (1-Click Auto-Python ^& Launch)
pushd "%~dp0"

echo ============================================================================
echo   CHAY THU NHANH RINPDF PRO v5.5.0 ^(TU DONG DO/CAI PYTHON ^& MO UNG DUNG^)
echo ============================================================================
echo.

if not exist "src\rinpdf_app.py" (
    echo [LOI] Khong tim thay tep src\rinpdf_app.py!
    echo Hay giai nen TOAN BO file ZIP ra mot thu muc truoc khi chay ^(.bat^).
    popd
    pause
    exit /b 1
)

set "PS_EXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS_EXE%" set "PS_EXE=powershell"

set "PY_PATH_FILE=%TEMP%\rinpdf_py_%RANDOM%_%RANDOM%.txt"
if exist "%PY_PATH_FILE%" del /f /q "%PY_PATH_FILE%" >nul 2>&1

"%PS_EXE%" -NoProfile -ExecutionPolicy Bypass -File "tools\ensure_python.ps1" -OutFile "%PY_PATH_FILE%"
set "PY_EXE="
if exist "%PY_PATH_FILE%" (
    for /f "usebackq delims=" %%P in ("%PY_PATH_FILE%") do set "PY_EXE=%%P"
    del /f /q "%PY_PATH_FILE%" >nul 2>&1
)

if not defined PY_EXE (
    echo.
    echo [LOI] Khong the tim hoac tu dong tai Python 3.11 ^(vui long kiem tra ket noi Internet^).
    echo Ban cung co the tai truc tiep bo cai Setup_RinPDF_Pro_v5.5.0.exe ^(chay ngay khong can Python^) tai:
    echo   https://github.com/RinPT95/RinPDF-Pro/releases/tag/v5.5.0
    popd
    pause
    exit /b 1
)

for %%I in ("%PY_EXE%") do set "PY_DIR=%%~dpI"
if "%PY_DIR:~-1%"=="\" set "PY_DIR=%PY_DIR:~0,-1%"
set "PATH=%PY_DIR%;%PY_DIR%\Scripts;%PATH%"
set "PYW_EXE=%PY_DIR%\pythonw.exe"

echo [OK] Da san sang Python: "%PY_EXE%"
echo.

echo [1/3] Kiem tra cu phap ^& thu vien can thiet...
"%PY_EXE%" -W error::SyntaxWarning -m py_compile src\rinpdf_app.py src\rinpdf_i18n.py
if errorlevel 1 (
    echo [LOI] Kiem tra cu phap that bai!
    popd
    pause
    exit /b 1
)

"%PY_EXE%" -c "import flask, fitz, PIL, docx, pdf2docx, openpyxl, pptx, cv2, numpy, google.genai, webview" >nul 2>nul
if errorlevel 1 (
    echo   Dang tu dong cai dat thu vien can thiet cho RinPDF ^(lan dau mat khoang 30-60 giay^)...
    "%PY_EXE%" -m pip install --upgrade pip --quiet >nul 2>&1
    "%PY_EXE%" -m pip install --prefer-binary --no-warn-script-location -r requirements.txt
    if errorlevel 1 (
        echo   Dang cai dat bo thu vien loi can thiet...
        "%PY_EXE%" -m pip install --prefer-binary --no-warn-script-location flask pymupdf Pillow pywebview python-docx pdf2docx openpyxl python-pptx opencv-python-headless numpy google-genai
    )
)

"%PY_EXE%" -c "import flask, fitz, PIL" >nul 2>nul
if errorlevel 1 (
    echo [LOI] Chua cai duoc thu vien Python can thiet. Hay kiem tra ket noi mang!
    popd
    pause
    exit /b 1
)

echo [2/3] Chay tu kiem thu he thong ^(--selftest^)...
"%PY_EXE%" src\rinpdf_app.py --selftest
if errorlevel 1 (
    echo [LOI] Tu kiem thu that bai!
    popd
    pause
    exit /b 1
)

echo [3/3] Dang khoi chay RinPDF Pro v5.5.0...
if exist "%PYW_EXE%" (
    start "" "%PYW_EXE%" "src\rinpdf_app.py"
) else (
    start "" "%PY_EXE%" "src\rinpdf_app.py"
)
popd
exit /b 0
