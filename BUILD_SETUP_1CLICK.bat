@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Dong Goi Bo Cai Dat Chuan Windows - RinPDF Pro v5.4.1
pushd "%~dp0"

echo ============================================================================
echo   TRINH DONG GOI BO CAI DAT TU DONG 1-CLICK: RINPDF PRO v5.4.1
echo   Xuat file: dist\Setup_RinPDF_Pro_v5.4.1.exe ^& SetupPackage_Win64.zip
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
    set /p PY_EXE=<"%PY_PATH_FILE%"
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

echo [1/5] Tat tien trinh RinPDF.exe dang chay ^(neu co^)...
taskkill /F /IM RinPDF.exe >nul 2>&1

echo [2/5] Kiem tra ^& cai dat thu vien can thiet ^(pywebview, pymupdf, pyinstaller...^)...
"%PY_EXE%" -m pip install --upgrade pip >nul 2>&1
"%PY_EXE%" -m pip install --prefer-binary --no-warn-script-location -r requirements.txt
if errorlevel 1 (
    echo [LOI] Khong cai duoc thu vien Python. Hay kiem tra ket noi mang!
    popd
    pause
    exit /b 1
)

echo [3/5] Kiem tra cu phap Python ^& tu kiem thu he thong...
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

echo [4/5] Bien dich RinPDF.exe ^(--onedir^) bang PyInstaller...
if exist "build_stage" rmdir /s /q "build_stage"
if exist "build_work" rmdir /s /q "build_work"
"%PY_EXE%" -m PyInstaller --noconfirm --onedir --windowed ^
  --name "RinPDF" ^
  --icon "assets\rinpdf_logo.ico" ^
  --add-data "assets\rinpdf_logo.ico;." ^
  --add-data "assets\rinpdf_logo.png;." ^
  --add-data "assets\rinpdf_logo.svg;." ^
  --distpath "build_stage" ^
  --workpath "build_work" ^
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

if not exist "build_stage\RinPDF\RinPDF.exe" (
    echo [LOI] Bien dich PyInstaller that bai!
    popd
    pause
    exit /b 1
)

"%PS_EXE%" -NoProfile -Command "$int='build_stage\RinPDF\_internal'; if (!(Test-Path $int)) { exit 2 }; $py=(& $env:PY_EXE -c 'import sys; print(sys.base_prefix)').Trim(); foreach ($d in @('vcruntime140.dll','vcruntime140_1.dll','msvcp140.dll','concrt140.dll')) { $dst=Join-Path $int $d; if (!(Test-Path $dst)) { foreach ($c in @((Join-Path $py $d),(Join-Path $env:SystemRoot \"System32\$d\"))) { if (Test-Path $c) { Copy-Item $c $dst -Force; break } } } }; $pd=Get-ChildItem $int -Filter 'python3*.dll' -File | Where-Object { $_.Name -match '^python3\d+\.dll$' } | Select-Object -First 1; if (!$pd -or $pd.Length -lt 2000000) { exit 3 }"
if errorlevel 1 (
    echo [LOI] Thieu hoac hong tep python3XX.dll trong build_stage\RinPDF\_internal!
    popd
    pause
    exit /b 1
)

for /f "usebackq delims=" %%V in (`"%PS_EXE%" -NoProfile -Command "$m = Select-String -Path 'installer\RinPDF_Setup.iss' -Pattern '#define\s+MyAppVersion\s+\"([0-9.]+)\"' | Select-Object -First 1; if ($m) { $m.Matches[0].Groups[1].Value } else { '5.4.1' }"`) do set "APP_VER=%%V"
if not defined APP_VER set "APP_VER=5.4.1"

echo [5/5] Dong goi Setup_RinPDF_Pro_v%APP_VER%.exe bang Inno Setup 6...
set "ISCC="
for %%P in (
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
    "C:\Program Files\Inno Setup 6\ISCC.exe"
    "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
) do (
    if exist "%%~P" set "ISCC=%%~P"
)

if not defined ISCC (
    echo [THONG BAO] May chua cai Inno Setup 6. Dang thu tu dong cai qua winget...
    winget install -e --id JRSoftware.InnoSetup --source winget --accept-source-agreements --accept-package-agreements
    for %%P in (
        "C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
        "C:\Program Files\Inno Setup 6\ISCC.exe"
        "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
    ) do (
        if exist "%%~P" set "ISCC=%%~P"
    )
)

if not defined ISCC (
    echo [CANH BAO] Chua tim thay Inno Setup 6 ^(ISCC.exe^).
    echo Ban chay doc lap da san sang tai: build_stage\RinPDF\RinPDF.exe
    echo Hay tai ^& cai Inno Setup 6 mien phi tai: https://jrsoftware.org/isinfo.php
    popd
    pause
    exit /b 0
)

"%ISCC%" "/DMyAppVersion=%APP_VER%" "installer\RinPDF_Setup.iss"
if errorlevel 1 (
    echo [LOI] Bien dich Inno Setup that bai!
    popd
    pause
    exit /b 1
)

"%PS_EXE%" -NoProfile -Command "$v='%APP_VER%'; $rel=\"dist\RinPDF_Pro_v${v}_SetupPackage\"; New-Item -ItemType Directory -Force -Path \"$rel\assets\",\"$rel\tools\" | Out-Null; Copy-Item \"dist\Setup_RinPDF_Pro_v${v}.exe\" \"$rel\setup.exe\" -Force; Copy-Item 'assets\*' \"$rel\assets\" -Recurse -Force; Copy-Item 'tools\*' \"$rel\tools\" -Recurse -Force; Copy-Item 'HuongDan_CaiDat.txt','LICENSE.txt' \"$rel\" -Force; Compress-Archive -Path \"$rel\*\" -DestinationPath \"dist\RinPDF_Pro_v${v}_SetupPackage_Win64.zip\" -Force"

echo.
echo ============================================================================
echo   HOAN TAT 100%%! BO CAI DAT DA SAN SANG TAI THU MUC dist\:
echo     - dist\Setup_RinPDF_Pro_v%APP_VER%.exe
echo     - dist\RinPDF_Pro_v%APP_VER%_SetupPackage_Win64.zip
echo ============================================================================
explorer "%~dp0dist"
popd
pause
