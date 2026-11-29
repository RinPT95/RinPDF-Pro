@echo off
chcp 65001 >nul
title Dong Goi Bo Cai Dat RinReadPDF Pro v3.9 (Installer / Setup Package)
cd /d "%~dp0"

echo ============================================================================
echo   DONG GOI BO CAI DAT HOAN CHINH (INSTALLER / SETUP PACKAGE)
echo   RinReadPDF Pro v3.9 - Copyright (c) Tien Pham - Dong Nai
echo ============================================================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo [LOI] Chua cai dat Python! Hay tai Python 3.11+ tai https://www.python.org/downloads/
    echo (Nho tick chon "Add Python to PATH" khi cai dat).
    pause
    exit /b 1
)

echo [1/5] Tat phien ban RinReadPDF cu neu dang chay...
taskkill /F /IM RinReadPDF.exe >nul 2>&1

echo [2/5] Kiem tra ^& cai dat thu vien can thiet (pywebview, pymupdf, pyinstaller...)...
python -m pip install -r requirements.txt

echo [3/5] Kiem tra cu phap ma nguon src\rinreadpdf_app.py...
python -m py_compile src\rinreadpdf_app.py
if %errorlevel% neq 0 (
    echo [LOI] Ma nguon co loi cu phap!
    pause
    exit /b 1
)

echo [4/5] Bien dich ung dung RinReadPDF Pro v3.9 bang PyInstaller (--onedir khoi dong sieu nhanh)...
if exist "build_stage" rmdir /s /q "build_stage"
if exist "build_work" rmdir /s /q "build_work"
python -m PyInstaller --noconfirm --onedir --windowed ^
  --name "RinReadPDF" ^
  --icon "assets\rinreadpdf_logo.ico" ^
  --add-data "assets\rinreadpdf_logo.ico;." ^
  --distpath "build_stage" ^
  --workpath "build_work" ^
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

if not exist "build_stage\RinReadPDF\RinReadPDF.exe" (
    echo [LOI] Dong goi PyInstaller that bai!
    pause
    exit /b 1
)

echo [5/5] Dong goi trinh cai dat Setup_RinReadPDF_Pro_v3.9.exe bang Inno Setup 6...
set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"

if "%ISCC%"=="" (
    echo.
    echo [THONG BAO] May chua cai Inno Setup 6. Dang thu tu dong cai dat qua winget...
    winget install -e --id JRSoftware.InnoSetup --source winget --accept-source-agreements --accept-package-agreements
    if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
    if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
    if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
)

if "%ISCC%"=="" (
    echo.
    echo [LOI] Khong tim thay Inno Setup 6 (ISCC.exe).
    echo Hay tai ^& cai Inno Setup 6 mien phi tai: https://jrsoftware.org/isinfo.php
    echo Sau do nhay dup lai file BUILD_SETUP_1CLICK.bat nay!
    pause
    exit /b 1
)

if not exist "dist" mkdir "dist"
"%ISCC%" "installer\RinReadPDF_Setup.iss"
if %errorlevel% neq 0 (
    echo [LOI] Qua trinh bien dich Inno Setup 6 that bai!
    pause
    exit /b 1
)

:: Tao thu muc Bo Cai Dat (Installer / Setup Package) hoan chinh gom setup.exe + tai nguyen!
set "REL_DIR=dist\RinReadPDF_Pro_v3.9_SetupPackage"
if exist "%REL_DIR%" rmdir /s /q "%REL_DIR%"
mkdir "%REL_DIR%"
mkdir "%REL_DIR%\assets"
mkdir "%REL_DIR%\tools"
copy /Y "dist\Setup_RinReadPDF_Pro_v3.9.exe" "%REL_DIR%\setup.exe" >nul
xcopy /E /I /Y "assets\*" "%REL_DIR%\assets\" >nul
xcopy /E /I /Y "tools\*" "%REL_DIR%\tools\" >nul
copy /Y "HuongDan_CaiDat.txt" "%REL_DIR%\" >nul
copy /Y "LICENSE.txt" "%REL_DIR%\" >nul

echo.
echo ============================================================================
echo   HOAN TAT 100%%! BO CAI DAT RINREADPDF PRO v3.9 DA SAN SANG:
echo     1. File cai dat duy nhat : dist\Setup_RinReadPDF_Pro_v3.9.exe
echo     2. Thu muc Bo cai dat    : dist\RinReadPDF_Pro_v3.9_SetupPackage\
echo        (gom setup.exe + thu muc assets\ + tools\ + HuongDan_CaiDat.txt)
echo ============================================================================
echo.
start "" explorer "%~dp0dist"
pause
