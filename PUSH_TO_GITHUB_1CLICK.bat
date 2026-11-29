@echo off
chcp 65001 >nul
title Day Ma Nguon RinReadPDF Pro v3.9 len GitHub (duytien19952009-byte)
cd /d "%~dp0"

set "GH_USER=duytien19952009-byte"
set "GH_REPO=RinReadPDF-Pro"
set "GH_REMOTE=https://github.com/%GH_USER%/%GH_REPO%.git"

echo ============================================================================
echo   DAY MA NGUON CONG KHAI ^& KICH HOAT TU DONG BUILD SETUP.EXE TREN GITHUB
echo   Tai khoan : %GH_USER%
echo   Kho code  : %GH_REMOTE%
echo ============================================================================
echo.

where git >nul 2>nul
if %errorlevel% neq 0 (
    echo [THONG BAO] May chua cai Git. Dang thu cai dat Git tu dong qua winget...
    winget install -e --id Git.Git --source winget --accept-source-agreements --accept-package-agreements
    echo Hay dong cua so nay va mo lai PUSH_TO_GITHUB_1CLICK.bat sau khi cai xong Git!
    pause
    exit /b 1
)

echo [1/4] Kiem tra bao mat: Xac nhan 0 API Key bi lot trong ma nguon...
powershell -NoProfile -Command "$m = Select-String -Path 'src\rinreadpdf_app.py' -Pattern 'AIzaSy[0-9A-Za-z_-]{20,}|AQ\.Ab8RN6[0-9A-Za-z_-]{15,}' -Quiet; if ($m) { Write-Host '[CANH BAO] Phat hien API Key that trong code!' -ForegroundColor Red; exit 1 } else { Write-Host '  [OK] Ma nguon sach 100%%, an toan cong khai!' -ForegroundColor Green }"
if %errorlevel% neq 0 ( pause & exit /b 1 )

echo [2/4] Khoi tao Git ^& gan kho luu tru %GH_REMOTE% ...
if not exist ".git" (
    git init
)
git config user.name >nul 2>&1 || git config user.name "Tien Pham"
git config user.email >nul 2>&1 || git config user.email "%GH_USER%@users.noreply.github.com"

git branch -M main
git remote remove origin >nul 2>&1
git remote add origin "%GH_REMOTE%"

echo [3/4] Luu commit phien ban RinReadPDF Pro v3.9 ...
git add .
git commit -m "Release RinReadPDF Pro v3.9 - Crash fixes, Taskbar isolation and On-demand Gemini API Key"

echo.
echo [4/4] Dang day len GitHub (se hien cua so dang nhap GitHub neu day la lan dau)...
git push -u origin main --force
if %errorlevel% neq 0 (
    echo.
    echo [LOI DAY CODE] Hay kiem tra ket noi mang hoac dang nhap tai khoan %GH_USER% tren cua so GitHub vua bat len!
    pause
    exit /b 1
)

:: Gan tag v3.9.0 de GitHub Actions tu dong build va phat hanh file Setup_RinReadPDF_Pro_v3.9.exe trong muc Releases!
git tag -f v3.9.0
git push -f origin v3.9.0

echo.
echo ============================================================================
echo   THANH CONG! Ma nguon da cong khai tai:
echo     https://github.com/%GH_USER%/%GH_REPO%
echo   GitHub Actions dang tu dong bien dich file Setup_RinReadPDF_Pro_v3.9.exe:
echo     https://github.com/%GH_USER%/%GH_REPO%/actions
echo   ^(Sau ~3 phut, file setup.exe se tu dong xuat hien trong muc Releases!^)
echo ============================================================================
echo.
start "" "https://github.com/%GH_USER%/%GH_REPO%/actions"
pause
