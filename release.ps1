<#
.SYNOPSIS
    Script dong goi, ky so Authenticode SHA-256 va phat hanh GitHub Release tu dong
    cho BHPP Report Auto (Windows PowerShell 5.1).

.EXAMPLE
    .\release.ps1 -Version "2.0.0" -Notes "Phat hanh v2.0.0: Giao dien UI/UX Pro Max, CV4.3, Auto-Updater"
    .\release.ps1 -Version "2.0.1" -Notes "Sua loi nho" -LocalOnly
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$Version,

    [string]$Notes = "Cap nhat phien ban moi.",

    [switch]$LocalOnly,

    [switch]$SkipGitPush
)

$ErrorActionPreference = "Stop"
$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RootDir

$AppName       = "BHPP Report Auto"
$AppDirName    = "BHPPReportAuto"
$RepoSlug      = "thanhbb86/Auto_Report_System"
$SpecFile      = Join-Path $RootDir "packaging\bhpp_report_auto.spec"
$IssFile       = Join-Path $RootDir "packaging\installer.iss"
$SignScript    = Join-Path $RootDir "packaging\sign_tool.ps1"
$UpdateZipName = "BHPPReportAuto_update.zip"
$TagName       = if ($Version.StartsWith("v")) { $Version } else { "v$Version" }
$CleanVer      = $Version.TrimStart("v", "V")

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  PHAT HANH PHIEN BAN $TagName — $AppName" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Cap nhat APP_VERSION trong version.py & xuat chung chi cong khai (.cer)
if (Test-Path "version.py") {
    $verContent = Get-Content "version.py" -Raw -Encoding UTF8
    $verContent = [regex]::Replace($verContent, 'APP_VERSION\s*=\s*"[^"]+"', "APP_VERSION = `"$CleanVer`"")
    [System.IO.File]::WriteAllText((Join-Path $RootDir "version.py"), $verContent, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "[1/7] Da cap nhat version.py -> $CleanVer" -ForegroundColor Green
}

& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -InitCert
if ($LASTEXITCODE -ne 0) { throw "Loi xuat chung chi ky so!" }

# 2. Build ung dung chinh bang PyInstaller (--onedir --noupx)
Write-Host "[2/7] Dang build ung dung chinh ($SpecFile)..." -ForegroundColor Yellow
& python -m PyInstaller --clean --noconfirm $SpecFile
if ($LASTEXITCODE -ne 0) { throw "PyInstaller build that bai!" }

$DistAppDir = Join-Path $RootDir "dist\$AppDirName"
$AppExe     = Join-Path $DistAppDir "BHPPReportAuto.exe"
if (-not (Test-Path $AppExe)) {
    throw "Khong tim thay file exe dau ra: $AppExe"
}

# Loai bo moi file bi mat khoi dist
$SecretPatterns = @("service_account.json", "credentials.json", "bot_email_pxvh.json", "config.json", "token.json", ".env", "*.pfx", "*.key")
foreach ($sec in $SecretPatterns) {
    Get-ChildItem -Path $DistAppDir -Recurse -Filter $sec -ErrorAction SilentlyContinue | Remove-Item -Force
}

# Ghi build_meta.json vao dist
$BuildId = Get-Date -Format "yyyyMMdd-HHmmss"
$BuiltAt = Get-Date -Format "dd/MM/yyyy HH:mm:ss"
$MetaObj = [ordered]@{
    version  = $CleanVer
    build_id = $BuildId
    built_at = $BuiltAt
    notes    = $Notes
} | ConvertTo-Json -Depth 4
[System.IO.File]::WriteAllText((Join-Path $DistAppDir "build_meta.json"), $MetaObj, (New-Object System.Text.UTF8Encoding($false)))

# 3. Ky so Authenticode SHA-256 + RFC 3161 Timestamp cho BHPPReportAuto.exe
Write-Host "[3/7] Dang ky so Authenticode SHA-256 cho BHPPReportAuto.exe..." -ForegroundColor Yellow
& powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -FilePath $AppExe
if ($LASTEXITCODE -ne 0) { throw "Ky so BHPPReportAuto.exe that bai!" }

# 4. Nen goi cap nhat tai cho ZIP + tinh SHA-256 + xuat version.json
$OutDir = Join-Path $RootDir "dist_installer"
New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

$ZipPath      = Join-Path $OutDir $UpdateZipName
$ShaPath      = "$ZipPath.sha256"
$ManifestPath = Join-Path $OutDir "version.json"

if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
Write-Host "[4/7] Dang nen goi cap nhat tai cho: $UpdateZipName..." -ForegroundColor Yellow

Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($DistAppDir, $ZipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)

$HashVal = (Get-FileHash -Path $ZipPath -Algorithm SHA256).Hash.ToLower()
[System.IO.File]::WriteAllText($ShaPath, "$HashVal  $UpdateZipName`n", (New-Object System.Text.UTF8Encoding($false)))

$ManifestObj = [ordered]@{
    version   = $CleanVer
    build_id  = $BuildId
    built_at  = $BuiltAt
    file_name = $UpdateZipName
    sha256    = $HashVal
    notes     = $Notes
} | ConvertTo-Json -Depth 4
[System.IO.File]::WriteAllText($ManifestPath, $ManifestObj, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "      SHA-256: $HashVal" -ForegroundColor Green

# 5. Bien dich & ky so bo cai Windows Inno Setup 6
Write-Host "[5/7] Dang bien dich va ky so bo cai Inno Setup 6..." -ForegroundColor Yellow
$IsccCandidates = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
)
$IsccExe = $IsccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
$SetupExePath = Join-Path $OutDir "BHPPReportAuto_Setup_v$CleanVer.exe"
if ($IsccExe) {
    & $IsccExe "/DMyAppVersion=$CleanVer" $IssFile
    if ($LASTEXITCODE -ne 0) { throw "Bien dich Inno Setup 6 that bai!" }
    & powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -FilePath $SetupExePath
    if ($LASTEXITCODE -ne 0) { throw "Ky so Setup.exe that bai!" }
    & powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -VerifyOnly -FilePath $AppExe
    & powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -VerifyOnly -FilePath $SetupExePath
    & powershell -NoProfile -ExecutionPolicy Bypass -File $SignScript -DefenderScan -FilePath $SetupExePath
} else {
    Write-Host "      [!] Khong tim thay ISCC.exe, bo qua build Setup.exe." -ForegroundColor Yellow
    $SetupExePath = $null
}

function Remove-BuildArtifacts {
    param(
        [string]$Root,
        [string]$SetupPath,
        [string[]]$TempFiles
    )
    Write-Host "[Cleanup] Dang don thu muc tam (build, dist) de khong giu ban portable..." -ForegroundColor Yellow
    foreach ($dirName in @("build", "dist")) {
        $targetDir = Join-Path $Root $dirName
        if (Test-Path -LiteralPath $targetDir) {
            Remove-Item -LiteralPath $targetDir -Recurse -Force
        }
    }
    if ($SetupPath -and (Test-Path -LiteralPath $SetupPath)) {
        foreach ($f in $TempFiles) {
            if ($f -and (Test-Path -LiteralPath $f)) {
                Remove-Item -LiteralPath $f -Force
            }
        }
    }
}

if ($LocalOnly) {
    Remove-BuildArtifacts -Root $RootDir -SetupPath $SetupExePath -TempFiles @($ZipPath, $ShaPath, $ManifestPath)
    if ($SetupExePath -and (Test-Path -LiteralPath $SetupExePath)) {
        Write-Host "`n[HOAN TAT - LOCAL ONLY] Bo cai duy nhat da san sang tai: $SetupExePath" -ForegroundColor Green
    } else {
        Write-Host "`n[HOAN TAT - LOCAL ONLY] Khong co Setup.exe, giu goi cap nhat tai: $OutDir" -ForegroundColor Yellow
    }
    exit 0
}

# 6. Commit & push ma nguon len GitHub (neu khong tat -SkipGitPush)
if (-not $SkipGitPush) {
    Write-Host "[6/7] Dang commit & push ma nguon len nhanh main..." -ForegroundColor Yellow
    git add -A
    $st = git status --porcelain
    if ($st) {
        git commit -m "Release ${TagName}: $Notes"
        if ($LASTEXITCODE -ne 0) { throw "git commit that bai!" }
    }
    git push origin main
    if ($LASTEXITCODE -ne 0) { throw "git push that bai!" }
}

# 7. Tao GitHub Release qua gh CLI
Write-Host "[7/7] Dang tao GitHub Release $TagName tren $RepoSlug..." -ForegroundColor Yellow
gh auth status | Out-Null
if ($LASTEXITCODE -ne 0) {
    throw "Chua dang nhap GitHub CLI! Hay chay 'gh auth login' truoc."
}

$bt = [string][char]96
$ReleaseBody = @(
    $Notes
    ""
    "---"
    "- **Phien ban:** ${bt}${TagName}${bt} (build ${bt}${BuildId}${bt})"
    "- **Cap nhat tai cho (In-Place Auto-Updater):** Mo ung dung -> **Quan Tri He Thong** -> **Kiem tra ban moi** -> **Cap nhat ngay & Khoi dong lai** (giu nguyen 100% cau hinh)."
    "- **SHA-256 (${bt}${UpdateZipName}${bt}):** ${bt}${HashVal}${bt}"
) -join "`n"

$Assets = @($ZipPath, $ShaPath, $ManifestPath)
if ($SetupExePath -and (Test-Path $SetupExePath)) {
    $Assets += $SetupExePath
}

$existingRelease = $false
$prevEap = $ErrorActionPreference
$ErrorActionPreference = "Continue"
& gh release view $TagName --repo $RepoSlug 2>$null | Out-Null
if ($LASTEXITCODE -eq 0) { $existingRelease = $true }
$ErrorActionPreference = $prevEap

if ($existingRelease) {
    gh release upload $TagName @Assets --repo $RepoSlug --clobber
    gh release edit $TagName --repo $RepoSlug --title "$AppName $TagName" --notes $ReleaseBody --latest
} else {
    gh release create $TagName @Assets --repo $RepoSlug --title "$AppName $TagName" --notes $ReleaseBody --latest
}
if ($LASTEXITCODE -ne 0) {
    throw "Tao / cap nhat GitHub Release that bai!"
}

Remove-BuildArtifacts -Root $RootDir -SetupPath $SetupExePath -TempFiles @($ZipPath, $ShaPath, $ManifestPath)

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host "  [THANH CONG] Da phat hanh $TagName!" -ForegroundColor Green
if ($SetupExePath -and (Test-Path -LiteralPath $SetupExePath)) {
    Write-Host "  File cai dat duy nhat (local): $SetupExePath" -ForegroundColor Green
}
Write-Host "  URL: https://github.com/$RepoSlug/releases/tag/$TagName" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
