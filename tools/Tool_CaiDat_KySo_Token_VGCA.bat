@echo off
setlocal EnableExtensions
chcp 65001 >nul
title Bo Cai Tu Dong Driver USB Token VGCA ^& VNPT-CA (RinPDF Pro v5.5.3)

:: 1. TU DONG NANG QUYEN ADMINISTRATOR (AN TOAN VOI DUONG DAN CHUA DAU NHAY DON / KY TU DAC BIET)
set "RIN_SELF_BAT=%~f0"
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Dang yeu cau quyen Administrator...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath $env:RIN_SELF_BAT -Verb RunAs"
    exit /b
)

cd /d "%~dp0"
set "DL_DIR=%TEMP%\RinPDF_BoCai_KySo"
set "EXT_DIR=%DL_DIR%\DaGiaiNen"
if not exist "%DL_DIR%" mkdir "%DL_DIR%"

set "ARCH=x64"
if "%PROCESSOR_ARCHITECTURE%"=="x86" if not defined PROCESSOR_ARCHITEW6432 set "ARCH=x86"

cls
echo ============================================================================
echo   BO CAI TU DONG DRIVER USB TOKEN, VGCA SIGN SERVICE ^& VNPT-CA PLUGIN
echo   Tich hop san trong RinPDF Pro v5.5.3 - He dieu hanh Windows %ARCH%
echo ============================================================================
echo.

echo [BUOC 1/4] Quet phan cung USB Token ^& Tu dong tai bo cai chinh hang...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference='SilentlyContinue';" ^
  "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;" ^
  "$dlDir = $env:DL_DIR;" ^
  "$arch = $env:ARCH;" ^
  "Write-Host '  -> Kiem tra thiet bi USB Token / SmartCard dang cam...' -ForegroundColor Cyan;" ^
  "$devs = Get-PnpDevice | Where-Object { $_.Class -match 'SmartCard' -or $_.FriendlyName -match 'Token|eToken|Bit4|SafeNet|VNPT|Viettel|Bkav|VGCA|Smart Card' };" ^
  "if ($devs) { foreach ($d in $devs) { Write-Host ('     [Phat hien] ' + $d.FriendlyName + ' (' + $d.Status + ')') -ForegroundColor Green } }" ^
  "else { Write-Host '     (Chua thay USB Token cam vao - van tiep tuc tai & cai du bo Driver VGCA + VNPT-CA)' -ForegroundColor Yellow };" ^
  "$headers = @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) RinPDF/5.5.3' };" ^
  "function Try-ScrapeAndDownload($pageUrl, $pattern, $outPrefix) {" ^
  "  try {" ^
  "    $r = Invoke-WebRequest -Uri $pageUrl -Headers $headers -UseBasicParsing -TimeoutSec 22;" ^
  "    $links = @();" ^
  "    foreach ($m in [regex]::Matches($r.Content, 'href\s*=\s*[\""'']([^""''#]+?\.(?:zip|exe|msi))(?:\?[^""'']*)?[\""'']', 'IgnoreCase')) {" ^
  "      $u = $m.Groups[1].Value;" ^
  "      if ($u -match $pattern) {" ^
  "        if ($u -notmatch '^https?://') { $base = ([uri]$pageUrl); $u = (New-Object System.Uri($base, $u)).AbsoluteUri }" ^
  "        if ($links -notcontains $u) { $links += $u }" ^
  "      }" ^
  "    }" ^
  "    $picked = $links | Where-Object { if ($arch -eq 'x64') { $_ -notmatch 'x86|32bit|win32' } else { $_ -notmatch 'x64|64bit|win64' } } | Select-Object -First 3;" ^
  "    if (-not $picked) { $picked = $links | Select-Object -First 2 };" ^
  "    $cnt = 0;" ^
  "    foreach ($u in $picked) {" ^
  "      $fn = [System.IO.Path]::GetFileName(([uri]$u).AbsolutePath);" ^
  "      if (-not $fn) { $fn = ($outPrefix + '_' + $cnt + '.zip') };" ^
  "      $dst = Join-Path $dlDir $fn;" ^
  "      if (Test-Path -LiteralPath $dst) { Write-Host ('  [Da co san] ' + $fn) -ForegroundColor Gray; $cnt++; continue }" ^
  "      Write-Host ('  [Dang tai tu dong] ' + $fn + ' ...') -ForegroundColor Cyan;" ^
  "      Invoke-WebRequest -Uri $u -Headers $headers -OutFile $dst -UseBasicParsing -TimeoutSec 120;" ^
  "      if ((Test-Path -LiteralPath $dst) -and ((Get-Item -LiteralPath $dst).Length -gt 50000)) { Write-Host ('  [OK] Tai xong: ' + $fn) -ForegroundColor Green; $cnt++ } else { Remove-Item -LiteralPath $dst -Force }" ^
  "    }" ^
  "    return $cnt;" ^
  "  } catch { return 0 }" ^
  "};" ^
  "$c1 = Try-ScrapeAndDownload 'https://ca.gov.vn/web/guest/tai-phan-mem' 'vgca|sign|bit4|safenet|etoken|pki|token|driver' 'VGCA';" ^
  "if ($c1 -eq 0) { $c1 = Try-ScrapeAndDownload 'https://ca.gov.vn' 'vgca|sign|bit4|safenet|etoken|pki|token' 'VGCA' };" ^
  "$c2 = Try-ScrapeAndDownload 'https://vnpt-ca.vn/download-page' 'vnpt|token|plugin|pki|driver|ca' 'VNPT_CA';" ^
  "$c3 = Try-ScrapeAndDownload 'https://dnis.dongnai.gov.vn' 'plugin|sign|vgca|kyso|setup' 'DNIS';" ^
  "Write-Host ('  -> Tong ket tu dong tai: VGCA=' + $c1 + ' goi, VNPT-CA=' + $c2 + ' goi, DNIS=' + $c3 + ' goi.') -ForegroundColor White;"

set "HAS_FILES=0"
for %%F in ("%DL_DIR%\*.zip" "%DL_DIR%\*.msi" "%DL_DIR%\*.exe") do set "HAS_FILES=1"

if "%HAS_FILES%"=="0" (
    echo.
    echo [THONG BAO] Cong ca.gov.vn / vnpt-ca.vn hien dang yeu cau tai truc tiep qua trinh duyet.
    echo He thong se mo san 3 trang chinh chu va thu muc BoCai_KySo:
    echo   1. https://ca.gov.vn/web/guest/tai-phan-mem  ^(Tai Driver Bit4ID/SafeNet + VGCA Sign Service^)
    echo   2. https://vnpt-ca.vn/download-page          ^(Tai Driver Token + VNPT-CA Plugin^)
    echo   3. https://dnis.dongnai.gov.vn               ^(Tai Plug-in ky so DNIS Dong Nai^)
    echo.
    echo Luu cac tep vua tai vao thu muc RinPDF_BoCai_KySo vua mo, sau do nhan phim bat ky de TU DONG CAI DAT!
    start "" "https://ca.gov.vn/web/guest/tai-phan-mem"
    start "" "https://vnpt-ca.vn/download-page"
    start "" "https://dnis.dongnai.gov.vn"
    start "" explorer "%DL_DIR%"
    echo.
    pause
)

echo.
echo [BUOC 2/4] Giai nen tat ca cac goi .zip trong RinPDF_BoCai_KySo...
for %%Z in ("%DL_DIR%\*.zip") do call :EXTRACT_ZIP "%%~fZ" "%%~nZ" "%%~nxZ"

echo.
echo [BUOC 3/4] Tu dong cai dat Driver USB Token truoc, sau do cai VGCA / VNPT Plugin...
for /r "%DL_DIR%" %%F in (*.msi) do call :INSTALL_MSI "%%~fF"
for /r "%DL_DIR%" %%F in (*.exe) do call :INSTALL_EXE "%%~fF"

echo.
echo [BUOC 4/4] Cau hinh he thong Windows ^& kich hoat tu dong doc Chung thu so USB Token...
echo   - Bat dich vu Smart Card ^(SCardSvr^), Device Enum ^(ScDeviceEnum^) ^& Tu dong nap chung thu ^(CertPropSvc^)...
sc config SCardSvr start= auto >nul 2>&1
net start SCardSvr >nul 2>&1
sc config ScDeviceEnum start= auto >nul 2>&1
net start ScDeviceEnum >nul 2>&1
sc config CertPropSvc start= auto >nul 2>&1
net start CertPropSvc >nul 2>&1

echo   - Bat chuan bao mat TLS 1.2 cho .NET Framework ^(64-bit va 32-bit^)...
reg add "HKLM\SOFTWARE\Microsoft\.NETFramework\v4.0.30319" /v "SchUseStrongCrypto" /t REG_DWORD /d 1 /f >nul 2>&1
reg add "HKLM\SOFTWARE\Wow6432Node\Microsoft\.NETFramework\v4.0.30319" /v "SchUseStrongCrypto" /t REG_DWORD /d 1 /f >nul 2>&1

echo   - Them dongnai.gov.vn, ca.gov.vn va vnpt-ca.vn vao Trusted Sites...
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\dongnai.gov.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\ca.gov.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\vnpt-ca.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1

echo   - Go chan ket noi Localhost cho dnis.dongnai.gov.vn tren Chrome va Edge...
reg add "HKLM\SOFTWARE\Policies\Google\Chrome\InsecurePrivateNetworkRequestsAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Policies\Google\Chrome\LocalNetworkAccessAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Policies\Microsoft\Edge\InsecurePrivateNetworkRequestsAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Policies\Microsoft\Edge\LocalNetworkAccessAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1

echo   - Khoi dong VGCA Sign Service ^(neu da cai^)...
if exist "C:\Program Files (x86)\VGCA Sign Service\VGCASignService.exe" start "" "C:\Program Files (x86)\VGCA Sign Service\VGCASignService.exe"
if exist "C:\Program Files\VGCA Sign Service\VGCASignService.exe" start "" "C:\Program Files\VGCA Sign Service\VGCASignService.exe"

echo.
echo ============================================================================
echo   HOAN TAT! Hay cam USB Token vao may va quay lai RinPDF Pro v5.5.3,
echo   phan mem se tu dong nhan dien dung Chung thu so de ky so ngay!
echo ============================================================================
echo.
pause
exit /b 0

:EXTRACT_ZIP
set "RIN_ZIP_SRC=%~1"
set "RIN_ZIP_DST=%EXT_DIR%\%~2"
set "RIN_ZIP_NM=%~3"
if not exist "%RIN_ZIP_DST%" mkdir "%RIN_ZIP_DST%"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Write-Host ('  [Giai nen] ' + $env:RIN_ZIP_NM + ' ...'); Expand-Archive -LiteralPath $env:RIN_ZIP_SRC -DestinationPath $env:RIN_ZIP_DST -Force"
exit /b 0

:INSTALL_MSI
set "FPATH=%~1"
set "FNAME=%~nx1"
if "%ARCH%"=="x64" (
    echo "%FPATH%" | findstr /i "Bit4ID SafeNet eToken VNPT" >nul && (
        echo "%FPATH%" | findstr /i "x86 32bit win32" >nul && exit /b 0
    )
)
powershell -NoProfile -Command "Write-Host ('  [Dang cai MSI] ' + $env:FNAME + ' ...')"
msiexec /i "%FPATH%" /passive /norestart
exit /b 0

:INSTALL_EXE
set "FPATH=%~1"
set "FNAME=%~nx1"
echo "%FNAME%" | findstr /i "unins" >nul && exit /b 0
if "%ARCH%"=="x64" (
    echo "%FPATH%" | findstr /i "Bit4ID SafeNet eToken VNPT" >nul && (
        echo "%FPATH%" | findstr /i "x86 32bit win32" >nul && exit /b 0
    )
)
powershell -NoProfile -Command "Write-Host ('  [Dang cai EXE] ' + $env:FNAME + ' ...')"
start /wait "" "%FPATH%"
exit /b 0
