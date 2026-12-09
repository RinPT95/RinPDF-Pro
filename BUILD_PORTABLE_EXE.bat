@echo off
chcp 65001 >nul
title Dong Goi Ban Portable 1 File Duy Nhat - RinPDF Pro v5.3.0
cd /d "%~dp0"

taskkill /F /IM RinPDF.exe >nul 2>&1
python -m pip install --prefer-binary -r requirements.txt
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
  --hidden-import "pythoncom" ^
  src\rinpdf_app.py

echo.
echo [HOAN TAT] Ban chay 1 file duy nhat tai: dist\RinPDF.exe
explorer "%~dp0dist"
pause
