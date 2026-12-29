<#
.SYNOPSIS
    Build & Sign Release Pipeline 1-lenh cho BHPP Report Auto v2.0
    1. Xuat chung chi cong khai (.cer) tu CNG noi bo
    2. Dong goi PyInstaller (--onedir + --noupx + PE Version Info)
    3. Ky so BHPPReportAuto.exe (SHA-256 + RFC 3161 Timestamp)
    4. Bien dich bo cai Inno Setup 6 (ISCC.exe)
    5. Ky so BHPPReportAuto_Setup_v2.0.0.exe (SHA-256 + RFC 3161 Timestamp)
    6. Cong kiem dinh: Verify Authenticode + Quet Windows Defender
#>

$ErrorActionPreference = "Stop"
$RootDir = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $RootDir

$SignScript = Join-Path $RootDir "packaging\sign_tool.ps1"
$SpecFile   = Join-Path $RootDir "packaging\bhpp_report_auto.spec"
$IssFile    = Join-Path $RootDir "packaging\installer.iss"
$AppExe     = Join-Path $RootDir "dist\BHPPReportAuto\BHPPReportAuto.exe"

# Doc phien ban tu version.py
$VerText = Get-Content (Join-Path $RootDir "version.py") -Raw -Encoding UTF8
$Ver = if ($VerText -match 'APP_VERSION\s*=\s*"([^"]+)"') { $Matches[1] } else { "2.0.0" }
$SetupExe = Join-Path $RootDir "dist_installer\BHPPReportAuto_Setup_v$Ver.exe"

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  BUILD & SIGN RELEASE: BHPP Report Auto v$Ver" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Xuat chung chi cong khai (.cer)
Write-Host "`n[1/6] Khoi tao va xuat chung chi cong khai (.cer)..." -ForegroundColor Yellow
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -InitCert
if ($LASTEXITCODE -ne 0) { throw "Loi xuat chung chi!" }

# 2. Dong goi PyInstaller --onedir --noupx
Write-Host "`n[2/6] Dang dong goi PyInstaller (--onedir --noupx)..." -ForegroundColor Yellow
& python -m PyInstaller --noconfirm --clean $SpecFile
if ($LASTEXITCODE -ne 0) { throw "PyInstaller build that bai!" }
if (-not (Test-Path $AppExe)) { throw "Khong tim thay file exe dau ra: $AppExe" }

# 3. Ky so BHPPReportAuto.exe
Write-Host "`n[3/6] Dang ky so Authenticode SHA-256 cho BHPPReportAuto.exe..." -ForegroundColor Yellow
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -FilePath $AppExe
if ($LASTEXITCODE -ne 0) { throw "Ky so BHPPReportAuto.exe that bai!" }

# 4. Bien dich Inno Setup 6
Write-Host "`n[4/6] Dang bien dich bo cai Inno Setup 6..." -ForegroundColor Yellow
$IsccCandidates = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
)
$IsccExe = $IsccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $IsccExe) { throw "Khong tim thay ISCC.exe (Inno Setup 6)!" }

& $IsccExe "/DMyAppVersion=$Ver" $IssFile
if ($LASTEXITCODE -ne 0) { throw "Bien dich Inno Setup 6 that bai!" }
if (-not (Test-Path $SetupExe)) { throw "Khong tim thay bo cai dau ra: $SetupExe" }

# 5. Ky so Setup.exe
Write-Host "`n[5/6] Dang ky so Authenticode SHA-256 cho bo cai Setup.exe..." -ForegroundColor Yellow
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -FilePath $SetupExe
if ($LASTEXITCODE -ne 0) { throw "Ky so Setup.exe that bai!" }

# 6. Pre-Release Gate: Verify + Defender Scan
Write-Host "`n[6/6] Cong kiem dinh truoc phat hanh (Verify + Defender Scan)..." -ForegroundColor Yellow
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -VerifyOnly -FilePath $AppExe
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -VerifyOnly -FilePath $SetupExe
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -DefenderScan -FilePath $AppExe
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -DefenderScan -FilePath $SetupExe

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host "  [HOAN TAT] Build & Sign thanh cong!" -ForegroundColor Green
Write-Host "  - App EXE  : $AppExe" -ForegroundColor Green
Write-Host "  - Setup EXE: $SetupExe" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
