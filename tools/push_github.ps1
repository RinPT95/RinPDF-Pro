$ErrorActionPreference = 'Stop'
try {
    [Console]::InputEncoding  = [System.Text.Encoding]::UTF8
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
} catch {}

# Xac dinh thu muc goc an toan voi moi duong dan (Unicode, khoang trang, dau ngoac (), [])
if ($PSScriptRoot) {
    $rootDir = Split-Path -Parent $PSScriptRoot
} else {
    $rootDir = (Get-Location).Path
}
Set-Location -LiteralPath $rootDir

$ghUser = "RinPT95"
$ghRepo = "RinPDF-Pro"
$curVer = "5.5.2"

function Read-CurrentVersion {
    param([string]$AppFile)
    if (Test-Path -LiteralPath $AppFile) {
        $text = [System.IO.File]::ReadAllText($AppFile, [System.Text.Encoding]::UTF8)
        $m = [regex]::Match($text, 'APP_VERSION\s*=\s*"([0-9]+(?:\.[0-9]+)*)')
        if ($m.Success) {
            return $m.Groups[1].Value.Trim()
        }
    }
    return "5.5.2"
}

function Find-GitExe {
    $cmd = Get-Command git -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -and (Test-Path -LiteralPath $cmd.Source)) {
        return $cmd.Source
    }
    $candidates = @(
        "C:\Program Files\Git\cmd\git.exe",
        "C:\Program Files\Git\bin\git.exe",
        "C:\Program Files (x86)\Git\cmd\git.exe"
    )
    if ($env:LOCALAPPDATA) {
        $candidates += (Join-Path $env:LOCALAPPDATA "Programs\Git\cmd\git.exe")
    }
    if ($env:USERPROFILE) {
        $candidates += (Join-Path $env:USERPROFILE "scoop\shims\git.exe")
    }
    foreach ($c in $candidates) {
        if ($c -and (Test-Path -LiteralPath $c)) {
            return $c
        }
    }
    return $null
}

try {
    $appFile = Join-Path $rootDir "src\rinpdf_app.py"
    $issFile = Join-Path $rootDir "installer\RinPDF_Setup.iss"
    $curVer = Read-CurrentVersion -AppFile $appFile

    Write-Host "============================================================================" -ForegroundColor Cyan
    Write-Host "  DAY MA NGUON RINPDF PRO & PHAT HANH BAN CAP NHAT TU DONG TREN GITHUB" -ForegroundColor Cyan
    Write-Host "  Tai khoan GitHub: $ghUser" -ForegroundColor White
    Write-Host "  Kho dich        : $ghRepo (Ghi chong truc tiep len kho RinPDF-Pro)" -ForegroundColor White
    Write-Host "  Phien ban code  : v$curVer" -ForegroundColor Green
    Write-Host "============================================================================" -ForegroundColor Cyan
    Write-Host ""

    $inRepo = Read-Host "Nhan Enter de day len kho [$ghRepo] hoac go ten kho khac"
    $ghRemote = "https://github.com/$ghUser/$ghRepo.git"
    if ($inRepo -and $inRepo.Trim() -ne "") {
        $repoTrim = $inRepo.Trim()
        if ($repoTrim -match '^https?://') {
            $ghRemote = $repoTrim
            if (-not $ghRemote.EndsWith(".git")) { $ghRemote = "$ghRemote.git" }
            if ($repoTrim -match 'github\.com/([^/]+)/([^/.]+)') {
                $ghUser = $Matches[1]
                $ghRepo = $Matches[2]
            }
        } else {
            $ghRepo = ($repoTrim -replace '\.git$', '').Trim('/')
            $ghRemote = "https://github.com/$ghUser/$ghRepo.git"
        }
    }

    $newVer = $curVer
    $inVer = Read-Host "Nhan Enter de phat hanh [v$curVer] hoac go so phien ban moi (vd 5.5.2)"
    if ($inVer -and $inVer.Trim() -ne "") {
        $cleaned = ($inVer.Trim() -replace '^[vV]+', '').Trim()
        if ($cleaned -match '^[0-9]+(\.[0-9]+){1,3}$') {
            $newVer = $cleaned
        } else {
            Write-Host "  [CANH BAO] Dinh dang phien ban '$inVer' khong hop le, giu nguyen v$curVer." -ForegroundColor Yellow
        }
    }

    $ghTag = "v$newVer"

    Write-Host ""
    Write-Host "  -> Dich day code : $ghRemote" -ForegroundColor White
    Write-Host "  -> Tag phat hanh : $ghTag (Ten phan mem & bo cai: RinPDF Pro $ghTag)" -ForegroundColor White
    Write-Host ""

    # Buoc 0: Tu dong nang phien ban dong bo toan bo tep ma nguon, .bat va bo test neu nguoi dung nhap so phien ban moi
    if ($newVer -ne $curVer) {
        Write-Host "[0/4] Dang tu dong nang so phien ban trong ma nguon len v$newVer ..." -ForegroundColor Cyan
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        $utf8Bom   = New-Object System.Text.UTF8Encoding($true)
        if (Test-Path -LiteralPath $appFile) {
            $c1 = [System.IO.File]::ReadAllText($appFile, [System.Text.Encoding]::UTF8)
            $c1 = ([regex]'APP_VERSION\s*=\s*"[0-9.]+\s*Pro"').Replace($c1, "APP_VERSION = `"$newVer Pro`"", 1)
            $c1 = ([regex]('"version":\s*"v' + [regex]::Escape($curVer) + '\s*Pro"')).Replace($c1, "`"version`": `"v$newVer Pro`"", 1)
            $c1 = ([regex]'<title>RinPDF Pro v[0-9.]+').Replace($c1, "<title>RinPDF Pro v$newVer", 1)
            $c1 = ([regex]'id="welcomeVerLbl">v[0-9.]+\s*Pro</span>').Replace($c1, "id=`"welcomeVerLbl`">v$newVer Pro</span>", 1)
            $c1 = ([regex]'sub:\s*"RinPDF Pro v[0-9.]+"').Replace($c1, "sub: `"RinPDF Pro v$newVer`"", 1)
            $c1 = ([regex]'assert APP_NAME == "RinPDF" and APP_VERSION == "[0-9.]+\s*Pro"').Replace($c1, "assert APP_NAME == `"RinPDF`" and APP_VERSION == `"$newVer Pro`"", 1)
            $c1 = ([regex]'st_j\.get\("version"\) == "[0-9.]+\s*Pro"').Replace($c1, "st_j.get(`"version`") == `"$newVer Pro`"", 1)
            $c1 = ([regex]'RINPDF v[0-9.]+ SELFTEST PASSED').Replace($c1, "RINPDF v$newVer SELFTEST PASSED", 1)
            [System.IO.File]::WriteAllText($appFile, $c1, $utf8NoBom)
        }
        if (Test-Path -LiteralPath $issFile) {
            $c2 = [System.IO.File]::ReadAllText($issFile, [System.Text.Encoding]::UTF8)
            $c2 = ([regex]'#define MyAppVersion "[0-9.]+"').Replace($c2, "#define MyAppVersion `"$newVer`"", 1)
            [System.IO.File]::WriteAllText($issFile, $c2, $utf8Bom)
        }
        $syncTargets = @(
            "CHAY_THU_RINPDF_1CLICK.bat",
            "BUILD_SETUP_1CLICK.bat",
            "BUILD_PORTABLE_EXE.bat",
            "tools\Tool_CaiDat_KySo_Token_VGCA.bat",
            "tests\test_rinpdf_100x.py",
            "verify\verify_regression_locks.py",
            "README.md",
            "HuongDan_CaiDat.txt"
        )
        foreach ($relSync in $syncTargets) {
            $tpSync = Join-Path $rootDir $relSync
            if (Test-Path -LiteralPath $tpSync) {
                $tx = [System.IO.File]::ReadAllText($tpSync, [System.Text.Encoding]::UTF8)
                $tx = $tx.Replace($curVer, $newVer)
                [System.IO.File]::WriteAllText($tpSync, $tx, $utf8NoBom)
            }
        }
        Write-Host "  [OK] Da cap nhat phien ban len v$newVer!" -ForegroundColor Green
    }

    # Chuyen sang Continue truoc khi goi chuong trinh ngoai (winget / git) de khong bi dung vi canh bao tren stderr
    $ErrorActionPreference = 'Continue'

    # Tim Git tren may
    $gitExe = Find-GitExe
    if (-not $gitExe) {
        Write-Host "[THONG BAO] May chua cai Git. Dang tu dong cai dat Git qua winget..." -ForegroundColor Yellow
        $wg = Get-Command winget -ErrorAction SilentlyContinue
        if ($wg) {
            & $wg.Source install -e --id Git.Git --source winget --accept-source-agreements --accept-package-agreements
            $gitExe = Find-GitExe
        }
    }
    if (-not $gitExe) {
        Write-Host ""
        Write-Host "[LOI] Khong tim thay Git tren may!" -ForegroundColor Red
        Write-Host "Hay tai va cai dat Git tai: https://git-scm.com/download/win" -ForegroundColor Yellow
        Write-Host "Sau khi cai xong, chay lai PUSH_TO_GITHUB_1CLICK.bat." -ForegroundColor Yellow
        exit 1
    }
    Write-Host "  [Git] Su dung: $gitExe" -ForegroundColor DarkGray

    # Buoc 1: Kiem tra bao mat API Key
    Write-Host "[1/4] Kiem tra bao mat: Xac nhan 0 API Key bi lot trong ma nguon..." -ForegroundColor Cyan
    if (-not (Test-Path -LiteralPath $appFile)) {
        Write-Host "[LOI] Khong tim thay tep src\rinpdf_app.py trong thu muc hien tai!" -ForegroundColor Red
        exit 1
    }
    $srcText = [System.IO.File]::ReadAllText($appFile, [System.Text.Encoding]::UTF8)
    if ($srcText -match 'AIzaSy[0-9A-Za-z_-]{20,}' -or $srcText -match 'AQ\.[0-9A-Za-z_.-]{35,}') {
        Write-Host "[CANH BAO] Phat hien API Key that trong src\rinpdf_app.py! Da dung day code de bao mat." -ForegroundColor Red
        exit 1
    }
    Write-Host "  [OK] Ma nguon sach 100%, an toan cong khai!" -ForegroundColor Green

    # Buoc 2: Khoi tao Git & gan kho luu tru
    Write-Host "[2/4] Khoi tao Git & gan kho luu tru $ghRemote ..." -ForegroundColor Cyan
    $safeDir = $rootDir -replace '\\', '/'
    & $gitExe config --global --add safe.directory $safeDir 2>$null

    if (-not (Test-Path -LiteralPath (Join-Path $rootDir ".git"))) {
        & $gitExe init
        if ($LASTEXITCODE -ne 0) { throw "git init that bai (ma loi $LASTEXITCODE)" }
    }

    $curName = (& $gitExe config user.name 2>$null)
    if (-not $curName) { & $gitExe config user.name "Tien Pham" }

    $curEmail = (& $gitExe config user.email 2>$null)
    if (-not $curEmail) { & $gitExe config user.email "$ghUser@users.noreply.github.com" }

    & $gitExe config credential.helper manager 2>$null
    & $gitExe remote remove origin 2>$null
    & $gitExe remote add origin $ghRemote
    if ($LASTEXITCODE -ne 0) { throw "Khong gan duoc remote origin ($ghRemote)" }

    # Buoc 3: Commit ma nguon & doi ten nhanh sang main (tuong thich moi phien ban Git)
    Write-Host "[3/4] Luu commit phien ban RinPDF Pro $ghTag ..." -ForegroundColor Cyan
    & $gitExe add -A
    if ($LASTEXITCODE -ne 0) { throw "git add that bai (ma loi $LASTEXITCODE)" }

    & $gitExe diff --cached --quiet
    if ($LASTEXITCODE -ne 0) {
        & $gitExe commit -m "Release RinPDF Pro $ghTag - Auto-Update & Full RinPDF Pro Upgrade"
        if ($LASTEXITCODE -ne 0) { throw "git commit that bai (ma loi $LASTEXITCODE)" }
    } else {
        Write-Host "  [OK] Khong co thay doi moi can commit, tiep tuc day len GitHub..." -ForegroundColor Green
    }

    & $gitExe rev-parse --verify HEAD >$null 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "Kho Git chua co commit nao de day len GitHub."
    }

    & $gitExe branch -M main
    if ($LASTEXITCODE -ne 0) { throw "Khong chuyen duoc nhanh sang main (ma loi $LASTEXITCODE)" }

    # Buoc 4: Day code & Tag len GitHub
    Write-Host ""
    Write-Host "[4/4] Dang day de len kho $ghUser/$ghRepo (neu lan dau se hien cua so dang nhap GitHub)..." -ForegroundColor Cyan
    & $gitExe push -u origin main --force
    if ($LASTEXITCODE -ne 0) {
        Write-Host ""
        Write-Host "[LOI DAY CODE] Khong day duoc len $ghRemote !" -ForegroundColor Red
        Write-Host "Goi y xu ly nhanh:" -ForegroundColor Yellow
        Write-Host "  1. Kiem tra da dang nhap dung tai khoan GitHub '$ghUser' tren cua so Git Credential Manager." -ForegroundColor Yellow
        Write-Host "  2. Neu may van luu tai khoan GitHub cu: Mo Windows Credential Manager -> Windows Credentials -> Xoa muc 'git:https://github.com' roi chay lai." -ForegroundColor Yellow
        exit 1
    }

    Write-Host "  -> Dang gan & day tag $ghTag de GitHub Actions tu dong build Setup_RinPDF_Pro_$ghTag.exe ..." -ForegroundColor Cyan
    & $gitExe tag -f $ghTag
    if ($LASTEXITCODE -ne 0) { throw "Khong gan duoc tag $ghTag (ma loi $LASTEXITCODE)" }
    & $gitExe push -f origin $ghTag
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[CANH BAO] Da day code len nhanh main, nhung chua day duoc tag $ghTag!" -ForegroundColor Yellow
        exit 1
    }

    Write-Host ""
    Write-Host "============================================================================" -ForegroundColor Green
    Write-Host "  THANH CONG 100%! Ma nguon RinPDF Pro $ghTag da duoc day len:" -ForegroundColor Green
    Write-Host "    https://github.com/$ghUser/$ghRepo" -ForegroundColor White
    Write-Host "  GitHub Actions dang tu dong build Setup_RinPDF_Pro_$ghTag.exe:" -ForegroundColor Green
    Write-Host "    https://github.com/$ghUser/$ghRepo/actions" -ForegroundColor White
    Write-Host "  Sau ~4 phut, cac may dang cai RinPDF Pro ban cu se TU DONG BAO CO BAN MOI" -ForegroundColor Yellow
    Write-Host "  va chi can bam [Cap nhat ngay] de nang cap len $ghTag!" -ForegroundColor Yellow
    Write-Host "============================================================================" -ForegroundColor Green
    Write-Host ""
    try { Start-Process "https://github.com/$ghUser/$ghRepo/actions" } catch {}
    exit 0
}
catch {
    Write-Host ""
    Write-Host "[LOI HE THONG] $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
