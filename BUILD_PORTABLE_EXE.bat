@echo off
chcp 65001 >nul
title Dong Goi Ban Chay Ngay Portable RinReadPDF.exe (v3.9)
cd /d "%~dp0"

taskkill /F /IM RinReadPDF.exe >nul 2>&1
python -m py_compile src\rinreadpdf_app.py
if %errorlevel% neq 0 ( pause & exit /b 1 )

if not exist "dist\Portable" mkdir "dist\Portable"
python -m PyInstaller --noconfirm --onefile --windowed ^
  --name "RinReadPDF" ^
  --icon "assets\rinreadpdf_logo.ico" ^
  --add-data "assets\rinreadpdf_logo.ico;." ^
  --distpath "dist\Portable" ^
  --workpath "build_work_portable" ^
  --collect-all webview ^
  --collect-all pythonnet ^
  --collect-all clr_loader ^
  --collect-all fitz ^
  --collect-all pdf2docx ^
  --collect-all docx ^
  --hidden-import "cv2" ^
  --hidden-import "numpy" ^
  --hidden-import "openpyxl" ^
  --hidden-import "pptx" ^
  --hidden-import "win32com.client" ^
  --hidden-import "pythoncom" ^
  src\rinreadpdf_app.py

if exist "dist\Portable\RinReadPDF.exe" (
    echo.
    echo [THANH CONG] File chay doc lap: dist\Portable\RinReadPDF.exe
    start "" explorer "%~dp0dist\Portable"
)
pause
