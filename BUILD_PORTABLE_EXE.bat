@echo off
chcp 65001 >nul
title Dong Goi Ban Portable 1 File Duy Nhat - RinPDF Pro v5.4.0
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [LOI] Chua tim thay Python tren may. Hay cai Python 3.11+ ^(64-bit^) tu python.org va tick "Add python.exe to PATH"!
    pause
    exit /b 1
)

taskkill /F /IM RinPDF.exe >nul 2>&1
echo [1/3] Cai dat thu vien can thiet...
python -m pip install --prefer-binary -r requirements.txt
if %errorlevel% neq 0 (
    echo [LOI] Khong cai duoc thu vien Python. Hay kiem tra ket noi mang!
    pause
    exit /b 1
)
echo [2/3] Kiem tra cu phap ^& tu kiem thu...
python -W error::SyntaxWarning -m py_compile src\rinpdf_app.py src\rinpdf_i18n.py
if %errorlevel% neq 0 (
    echo [LOI] Loi cu phap Python!
    pause
    exit /b 1
)
python src\rinpdf_app.py --selftest
if %errorlevel% neq 0 (
    echo [LOI] Tu kiem thu selftest that bai!
    pause
    exit /b 1
)
echo [3/3] Bien dich RinPDF.exe ^(--onefile^) bang PyInstaller...
python -m PyInstaller --noconfirm --onefile --windowed ^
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
    pause
    exit /b 1
)

echo.
echo [HOAN TAT] Ban chay 1 file duy nhat tai: dist\RinPDF.exe
explorer "%~dp0dist"
pause
