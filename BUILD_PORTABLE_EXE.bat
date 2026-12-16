@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Dong Goi Ban Portable 1 File Duy Nhat - RinPDF Pro v5.5.0
pushd "%~dp0"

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
    echo [LOI] Khong the tim hoac tu dong tai Python 3.11 ^(64-bit^). Vui long kiem tra ket noi Internet!
    popd
    pause
    exit /b 1
)

for %%I in ("%PY_EXE%") do set "PY_DIR=%%~dpI"
if "%PY_DIR:~-1%"=="\" set "PY_DIR=%PY_DIR:~0,-1%"
set "PATH=%PY_DIR%;%PY_DIR%\Scripts;%PATH%"
echo [OK] Su dung Python: "%PY_EXE%"
echo.

taskkill /F /IM RinPDF.exe >nul 2>&1
echo [1/3] Cai dat thu vien can thiet...
"%PY_EXE%" -m pip install --upgrade pip >nul 2>&1
"%PY_EXE%" -m pip install --prefer-binary --no-warn-script-location -r requirements.txt
if errorlevel 1 (
    echo [LOI] Khong cai duoc thu vien Python. Hay kiem tra ket noi mang!
    popd
    pause
    exit /b 1
)
echo [2/3] Kiem tra cu phap, tu kiem thu ^& khoa bao ve chuc nang...
"%PY_EXE%" -W error::SyntaxWarning -m py_compile src\rinpdf_app.py src\rinpdf_i18n.py
if errorlevel 1 (
    echo [LOI] Loi cu phap Python!
    popd
    pause
    exit /b 1
)
"%PY_EXE%" src\rinpdf_app.py --selftest
if errorlevel 1 (
    echo [LOI] Tu kiem thu selftest that bai!
    popd
    pause
    exit /b 1
)
if exist "verify\verify_regression_locks.py" (
    "%PY_EXE%" verify\verify_regression_locks.py
    if errorlevel 1 (
        echo [LOI] Kiem tra khoa bao ve chuc nang ^(regression locks^) that bai!
        popd
        pause
        exit /b 1
    )
)
echo [3/3] Bien dich RinPDF.exe ^(--onefile^) bang PyInstaller...
"%PY_EXE%" -m PyInstaller --noconfirm --onefile --windowed ^
  --name "RinPDF" ^
  --icon "assets\rinpdf_logo.ico" ^
  --add-data "assets\rinpdf_logo.ico;." ^
  --add-data "assets\rinpdf_logo.png;." ^
  --add-data "assets\rinpdf_logo.svg;." ^
  --distpath "dist" ^
  --workpath "build_work_portable" ^
  --collect-all webview ^
  --collect-all pythonnet ^
  --collect-all clr_loader ^
  --collect-all pymupdf ^
  --collect-all fitz ^
  --collect-all pdf2docx ^
  --collect-all docx ^
  --collect-all google.genai ^
  --hidden-import "google.genai" ^
  --hidden-import "google.genai.types" ^
  --hidden-import "httpx" ^
  --hidden-import "httpx2" ^
  --hidden-import "pydantic" ^
  --hidden-import "cv2" ^
  --hidden-import "numpy" ^
  --hidden-import "openpyxl" ^
  --hidden-import "pptx" ^
  --hidden-import "win32com.client" ^
  --paths "src" ^
  --hidden-import "rinpdf_i18n" ^
  --hidden-import "pythoncom" ^
  src\rinpdf_app.py

if not exist "dist\RinPDF.exe" (
    echo [LOI] Bien dich PyInstaller that bai!
    popd
    pause
    exit /b 1
)

echo.
echo [HOAN TAT] Ban chay 1 file duy nhat tai: dist\RinPDF.exe
explorer "%~dp0dist"
popd
pause
