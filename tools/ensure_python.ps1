param(
    [string]$OutFile = ""
)

$ErrorActionPreference = "Stop"

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
} catch {}

function Write-PythonResult([string]$PyPath) {
    if (-not [string]::IsNullOrWhiteSpace($OutFile)) {
        $enc = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($OutFile, $PyPath.Trim(), $enc)
    } else {
        Write-Output $PyPath.Trim()
    }
}

function Test-WorkingPython64([string]$Candidate, [bool]$PreferLts = $false) {
    if ([string]::IsNullOrWhiteSpace($Candidate)) { return $null }
    try {
        if (-not (Test-Path -LiteralPath $Candidate -PathType Leaf)) { return $null }
        $item = Get-Item -LiteralPath $Candidate -ErrorAction SilentlyContinue
        if (-not $item) { return $null }
        # Skip Microsoft Store 0-byte / AppExecutionAlias stub in WindowsApps
        if ($Candidate -match '(?i)\\Microsoft\\WindowsApps\\' -and $item.Length -lt 10240) {
            return $null
        }
        if ($PreferLts) {
            $code = "import sys, struct; ok = ((3, 10) <= sys.version_info[:2] <= (3, 13)) and (struct.calcsize('P') * 8 == 64); print(sys.executable if ok else '')"
        } else {
            $code = "import sys, struct; ok = (sys.version_info >= (3, 10)) and (struct.calcsize('P') * 8 == 64); print(sys.executable if ok else '')"
        }
        $out = & $Candidate -c $code 2>$null
        if ($LASTEXITCODE -eq 0 -and $out) {
            $resolved = ($out | Select-Object -Last 1).ToString().Trim()
            if ($resolved -and (Test-Path -LiteralPath $resolved -PathType Leaf)) {
                return $resolved
            }
        }
    } catch {}
    return $null
}

function Find-ExistingPython64 {
    $repoRoot = Split-Path -Parent $PSScriptRoot
    $candidates = New-Object System.Collections.Generic.List[string]

    # 1. Local venv or cached RinPDF Portable Python 3.11
    foreach ($rel in @(".venv\Scripts\python.exe", "venv\Scripts\python.exe", ".python\python.exe")) {
        $p = Join-Path $repoRoot $rel
        if (Test-Path -LiteralPath $p -PathType Leaf) { [void]$candidates.Add($p) }
    }
    if ($env:LOCALAPPDATA) {
        [void]$candidates.Add((Join-Path $env:LOCALAPPDATA "RinPDF\Python311\python.exe"))
    }

    # 2. Official Windows Python Launcher (py.exe) - works even when python.exe is NOT in PATH
    $pyLaunchers = @()
    if ($env:SystemRoot) { $pyLaunchers += (Join-Path $env:SystemRoot "py.exe") }
    if ($env:LOCALAPPDATA) { $pyLaunchers += (Join-Path $env:LOCALAPPDATA "Programs\Python\Launcher\py.exe") }
    $cmdPy = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($cmdPy -and $cmdPy.Source) { $pyLaunchers += $cmdPy.Source }

    foreach ($pyL in ($pyLaunchers | Select-Object -Unique)) {
        if ($pyL -and (Test-Path -LiteralPath $pyL -PathType Leaf)) {
            foreach ($tag in @("-3.11", "-3.12", "-3.13", "-3.10", "-3")) {
                try {
                    $pOut = & $pyL $tag -c "import sys; print(sys.executable)" 2>$null
                    if ($LASTEXITCODE -eq 0 -and $pOut) {
                        $exe = ($pOut | Select-Object -Last 1).ToString().Trim()
                        if ($exe) { [void]$candidates.Add($exe) }
                    }
                } catch {}
            }
        }
    }

    # 3. Standard user & system Python directories on Windows
    $searchRoots = @()
    if ($env:LOCALAPPDATA) { $searchRoots += (Join-Path $env:LOCALAPPDATA "Programs\Python") }
    if ($env:ProgramFiles) { $searchRoots += $env:ProgramFiles }
    $searchRoots += "C:\"
    foreach ($root in $searchRoots) {
        foreach ($ver in @("Python311", "Python312", "Python313", "Python310", "Python314")) {
            [void]$candidates.Add((Join-Path (Join-Path $root $ver) "python.exe"))
        }
        try {
            if (Test-Path -LiteralPath $root -PathType Container) {
                Get-ChildItem -Path $root -Filter "Python3*" -Directory -ErrorAction SilentlyContinue |
                    Sort-Object Name -Descending |
                    ForEach-Object { [void]$candidates.Add((Join-Path $_.FullName "python.exe")) }
            }
        } catch {}
    }

    # 4. Conda / Miniconda locations
    foreach ($condaDir in @(
        (Join-Path $env:USERPROFILE "miniconda3"),
        (Join-Path $env:USERPROFILE "anaconda3"),
        "C:\ProgramData\miniconda3",
        "C:\ProgramData\anaconda3"
    )) {
        if ($condaDir) { [void]$candidates.Add((Join-Path $condaDir "python.exe")) }
    }

    # 5. Windows Registry (HKCU & HKLM PythonCore InstallPath)
    foreach ($regBase in @(
        "HKCU:\Software\Python\PythonCore",
        "HKLM:\Software\Python\PythonCore",
        "HKLM:\Software\WOW6432Node\Python\PythonCore"
    )) {
        try {
            if (Test-Path $regBase) {
                Get-ChildItem -Path $regBase -ErrorAction SilentlyContinue | Sort-Object PSChildName -Descending | ForEach-Object {
                    $ipKey = Join-Path $_.PSPath "InstallPath"
                    if (Test-Path $ipKey) {
                        $props = Get-ItemProperty -Path $ipKey -ErrorAction SilentlyContinue
                        if ($props.ExecutablePath) { [void]$candidates.Add([string]$props.ExecutablePath) }
                        if ($props.'(default)') { [void]$candidates.Add((Join-Path ([string]$props.'(default)') "python.exe")) }
                    }
                }
            }
        } catch {}
    }

    # 6. PATH entries for python.exe
    try {
        Get-Command python.exe -All -ErrorAction SilentlyContinue | ForEach-Object {
            if ($_.Source) { [void]$candidates.Add([string]$_.Source) }
        }
    } catch {}

    $uniqueCandidates = $candidates | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique

    # Pass 1: Prefer Python 3.10 - 3.13 (64-bit) with 100% prebuilt binary wheel support
    foreach ($cand in $uniqueCandidates) {
        $ok = Test-WorkingPython64 -Candidate $cand -PreferLts $true
        if ($ok) { return $ok }
    }
    # Pass 2: Any working 64-bit Python >= 3.10
    foreach ($cand in $uniqueCandidates) {
        $ok = Test-WorkingPython64 -Candidate $cand -PreferLts $false
        if ($ok) { return $ok }
    }
    return $null
}

function Download-FileFast([string]$Url, [string]$Dest) {
    $curlExe = Join-Path $env:SystemRoot "System32\curl.exe"
    if (Test-Path -LiteralPath $curlExe -PathType Leaf) {
        & $curlExe -fSL --retry 3 --connect-timeout 20 -o $Dest $Url
        if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $Dest) -and ((Get-Item -LiteralPath $Dest).Length -gt 5000000)) {
            return $true
        }
    }
    try {
        $wc = New-Object System.Net.WebClient
        $wc.DownloadFile($Url, $Dest)
        if ((Test-Path -LiteralPath $Dest) -and ((Get-Item -LiteralPath $Dest).Length -gt 5000000)) {
            return $true
        }
    } catch {}
    try {
        Invoke-WebRequest -Uri $Url -OutFile $Dest -UseBasicParsing
        if ((Test-Path -LiteralPath $Dest) -and ((Get-Item -LiteralPath $Dest).Length -gt 5000000)) {
            return $true
        }
    } catch {}
    return $false
}

function Install-PortablePython311 {
    $baseAppDir = if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA "RinPDF" } else { Join-Path $env:TEMP "RinPDF" }
    $targetDir = Join-Path $baseAppDir "Python311"
    $tmpDir = Join-Path $env:TEMP ("rinpdf_py311_" + [guid]::NewGuid().ToString("N").Substring(0, 8))

    Write-Host "[TU DONG] May chua co Python 64-bit (hoac chua them vao PATH)." -ForegroundColor Yellow
    Write-Host "[TU DONG] Dang tu dong tai Python 3.11.9 Portable chuan 64-bit (~16.6 MB, khong can cai thu cong)..." -ForegroundColor Cyan

    try {
        New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null
        $nupkgZip = Join-Path $tmpDir "python.3.11.9.zip"
        $nugetUrl = "https://api.nuget.org/v3-flatcontainer/python/3.11.9/python.3.11.9.nupkg"

        if (Download-FileFast -Url $nugetUrl -Dest $nupkgZip) {
            $extDir = Join-Path $tmpDir "extracted"
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            [System.IO.Compression.ZipFile]::ExtractToDirectory($nupkgZip, $extDir)
            $toolsDir = Join-Path $extDir "tools"
            if (Test-Path -LiteralPath (Join-Path $toolsDir "python.exe") -PathType Leaf) {
                if (Test-Path -LiteralPath $targetDir) {
                    Remove-Item -LiteralPath $targetDir -Recurse -Force -ErrorAction SilentlyContinue
                }
                New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
                Get-ChildItem -LiteralPath $toolsDir -Force | Copy-Item -Destination $targetDir -Recurse -Force
                $pyExe = Join-Path $targetDir "python.exe"
                $verified = Test-WorkingPython64 -Candidate $pyExe -PreferLts $true
                if ($verified) {
                    & $verified -m pip --version >$null 2>&1
                    if ($LASTEXITCODE -ne 0) {
                        & $verified -m ensurepip --upgrade >$null 2>&1
                        & $verified -m pip --version >$null 2>&1
                    }
                    if ($LASTEXITCODE -eq 0) {
                        Write-Host "[OK] Da kich hoat Python 3.11.9 Portable thanh cong!" -ForegroundColor Green
                        return $verified
                    }
                }
            }
        }
    } catch {
        Write-Host "[THONG BAO] Khong tai duoc goi Portable NuGet, chuyen sang bo cai chinh thuc python.org..." -ForegroundColor Yellow
    } finally {
        if (Test-Path -LiteralPath $tmpDir) {
            Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    # Fallback 2: Official python.org silent user-scope installer (no UAC admin required)
    try {
        $instExe = Join-Path $env:TEMP "python-3.11.9-amd64.exe"
        $pyOrgUrl = "https://www.python.org/ftp/python/3.11.9/python-3.11.9-amd64.exe"
        Write-Host "[TU DONG] Dang tai bo cai Python 3.11.9 (64-bit) chinh thuc tu python.org..." -ForegroundColor Cyan
        if (Download-FileFast -Url $pyOrgUrl -Dest $instExe) {
            Write-Host "[TU DONG] Dang cai dat ngam Python 3.11.9 cho tai khoan hien tai (vui long cho 20-40 giay)..." -ForegroundColor Cyan
            $proc = Start-Process -FilePath $instExe -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_test=0 Include_pip=1 Include_launcher=1" -Wait -PassThru
            Remove-Item -LiteralPath $instExe -Force -ErrorAction SilentlyContinue
            $foundAfter = Find-ExistingPython64
            if ($foundAfter) {
                Write-Host "[OK] Da cai dat Python 3.11.9 thanh cong!" -ForegroundColor Green
                return $foundAfter
            }
        }
    } catch {}

    # Fallback 3: winget user-scope silent install
    try {
        $wg = Get-Command winget.exe -ErrorAction SilentlyContinue
        if ($wg) {
            Write-Host "[TU DONG] Dang thu cai Python 3.11 qua Windows Package Manager (winget)..." -ForegroundColor Cyan
            & $wg.Source install -e --id Python.Python.3.11 --scope user --silent --accept-package-agreements --accept-source-agreements
            $foundWg = Find-ExistingPython64
            if ($foundWg) { return $foundWg }
        }
    } catch {}

    return $null
}

$found = Find-ExistingPython64
if (-not $found) {
    $found = Install-PortablePython311
}

if ($found) {
    Write-PythonResult -PyPath $found
    exit 0
}

exit 1
