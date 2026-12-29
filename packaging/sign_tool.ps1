<#
.SYNOPSIS
    Cong cu ky so Authenticode SHA-256 + RFC 3161 Timestamp va quet Windows Defender
    cho BHPP Report Auto (Windows PowerShell 5.1).

.DESCRIPTION
    - Tai su dung chung chi ky so noi bo dung chung trong Cert:\CurrentUser\My
      (Thumbprint: 98E047EB51BCF832727D41B57FE70EA6B21ED27D — ThuyDienDaiNinh Internal CodeSigning).
    - Khoa bi mat luu trong Windows CNG, KHONG xuat .pfx/.key/.pwd len repo.
    - Chi xuat tep chung chi cong khai (.cer) + cert_info.json ra thu muc certs\.
#>

param(
    [switch]$ListCerts,
    [switch]$InitCert,
    [switch]$VerifyOnly,
    [switch]$DefenderScan,
    [string]$Thumbprint = "98E047EB51BCF832727D41B57FE70EA6B21ED27D",
    [string[]]$FilePath = @(),
    [string]$Subject = "CN=Thuy Dien Dai Ninh - Noi Bo, O=Nha May Thuy Dien Dai Ninh",
    [string]$FriendlyName = "ThuyDienDaiNinh Internal CodeSigning",
    [string]$PublicCerName = "ThuyDienDaiNinh_CodeSigning.cer",
    [int]$ValidYears = 10
)

$ErrorActionPreference = "Stop"
$RootDir = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$CertsDir = Join-Path $RootDir "certs"
$CerPath = Join-Path $CertsDir $PublicCerName
$MetaPath = Join-Path $CertsDir "cert_info.json"

function Get-ValidCodeSignCerts {
    return @(
        Get-ChildItem -Path "Cert:\CurrentUser\My" -CodeSigningCert -ErrorAction SilentlyContinue |
            Where-Object { $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date) } |
            Sort-Object NotAfter -Descending
    )
}

function Get-CodeSignCert {
    if ($Thumbprint) {
        $tpClean = ($Thumbprint -replace '\s+', '').ToUpper()
        $found = Get-ChildItem -Path "Cert:\CurrentUser\My\$tpClean" -ErrorAction SilentlyContinue
        if ($found -and $found.HasPrivateKey -and $found.NotAfter -gt (Get-Date)) {
            return $found
        }
        throw "Khong tim thay chung chi hop le voi Thumbprint=$tpClean trong Cert:\CurrentUser\My"
    }

    if (Test-Path $MetaPath) {
        try {
            $meta = Get-Content $MetaPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($meta.thumbprint) {
                $found = Get-ChildItem -Path "Cert:\CurrentUser\My\$($meta.thumbprint)" -ErrorAction SilentlyContinue
                if ($found -and $found.HasPrivateKey -and $found.NotAfter -gt (Get-Date)) {
                    return $found
                }
            }
        } catch {}
    }

    return (Get-ValidCodeSignCerts | Where-Object { $_.FriendlyName -eq $FriendlyName } | Select-Object -First 1)
}

function Export-CertMetadata {
    param([Parameter(Mandatory = $true)]$Cert)
    New-Item -ItemType Directory -Path $CertsDir -Force | Out-Null
    Export-Certificate -Cert $Cert -FilePath $CerPath -Type CERT -Force | Out-Null

    $metaObj = [ordered]@{
        friendly_name = $Cert.FriendlyName
        subject       = $Cert.Subject
        thumbprint    = $Cert.Thumbprint
        not_before    = $Cert.NotBefore.ToString("yyyy-MM-dd HH:mm:ss")
        not_after     = $Cert.NotAfter.ToString("yyyy-MM-dd HH:mm:ss")
        public_cer    = $PublicCerName
    }
    $metaJson = $metaObj | ConvertTo-Json -Depth 3
    [System.IO.File]::WriteAllText($MetaPath, $metaJson, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "[SIGN] Da xuat chung chi cong khai: $CerPath" -ForegroundColor Green
}

function Ensure-CodeSignCert {
    $cert = Get-CodeSignCert
    if (-not $cert) {
        throw "Khong tim thay chung chi ky so trong Cert:\CurrentUser\My!"
    }
    Write-Host "[SIGN] Dang tai su dung chung chi noi bo: $($cert.FriendlyName) ($($cert.Thumbprint))" -ForegroundColor Green
    Export-CertMetadata -Cert $cert
    return $cert
}

function Invoke-SignSingleFile {
    param(
        [Parameter(Mandatory = $true)][string]$TargetPath,
        [Parameter(Mandatory = $true)]$Cert
    )

    if (-not (Test-Path $TargetPath)) {
        throw "Khong tim thay tep can ky: $TargetPath"
    }

    $fullPath = (Resolve-Path $TargetPath).Path
    $tsServers = @(
        "http://timestamp.digicert.com",
        "http://timestamp.sectigo.com"
    )

    $signed = $false
    foreach ($ts in $tsServers) {
        try {
            $res = Set-AuthenticodeSignature -FilePath $fullPath -Certificate $Cert -HashAlgorithm SHA256 -TimestampServer $ts -ErrorAction Stop
            if ($res.SignerCertificate -and $res.SignerCertificate.Thumbprint -eq $Cert.Thumbprint) {
                $signed = $true
                Write-Host "[SIGN] Da ky + RFC 3161 timestamp ($ts): $(Split-Path -Leaf $fullPath)" -ForegroundColor Green
                break
            }
        } catch {
            Write-Host "[SIGN] Canh bao: Khong ket noi duoc timestamp $ts ($($_.Exception.Message))" -ForegroundColor Yellow
        }
    }

    if (-not $signed) {
        $res = Set-AuthenticodeSignature -FilePath $fullPath -Certificate $Cert -HashAlgorithm SHA256 -ErrorAction Stop
        if (-not $res.SignerCertificate -or $res.SignerCertificate.Thumbprint -ne $Cert.Thumbprint) {
            throw "Ky so that bai cho tep: $fullPath (Status: $($res.Status))"
        }
        Write-Host "[SIGN] Da ky offline (khong timestamp): $(Split-Path -Leaf $fullPath)" -ForegroundColor Yellow
    }

    $check = Get-AuthenticodeSignature -FilePath $fullPath
    $hasTs = if ($check.TimeStamperCertificate) { "Co timestamp" } else { "Khong timestamp" }
    if ($check.Status -eq "Valid") {
        Write-Host "[VERIFY] $(Split-Path -Leaf $fullPath) -> Valid ($hasTs)" -ForegroundColor Green
    } elseif ($check.SignerCertificate -and $check.SignerCertificate.Thumbprint -eq $Cert.Thumbprint) {
        Write-Host "[VERIFY] $(Split-Path -Leaf $fullPath) -> Da ky hop le ($hasTs | Cai .cer 1 lan de Windows hien Valid)" -ForegroundColor Cyan
    } else {
        throw "Xac minh chu ky that bai cho $fullPath (Status=$($check.Status))"
    }
}

function Find-MpCmdRun {
    $platformRoot = Join-Path $env:ProgramData "Microsoft\Windows Defender\Platform"
    if (Test-Path $platformRoot) {
        $latest = Get-ChildItem -Path $platformRoot -Directory -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending |
            ForEach-Object { Join-Path $_.FullName "MpCmdRun.exe" } |
            Where-Object { Test-Path $_ } |
            Select-Object -First 1
        if ($latest) { return $latest }
    }
    $fallback = Join-Path $env:ProgramFiles "Windows Defender\MpCmdRun.exe"
    if (Test-Path $fallback) { return $fallback }
    return $null
}

function Invoke-DefenderScanFile {
    param([Parameter(Mandatory = $true)][string]$TargetPath)

    if (-not (Test-Path $TargetPath)) {
        throw "Khong tim thay tep can quet: $TargetPath"
    }
    $fullPath = (Resolve-Path $TargetPath).Path
    $mp = Find-MpCmdRun
    if (-not $mp) {
        Write-Host "[DEFENDER] Khong tim thay MpCmdRun.exe tren may nay (bo qua quet Defender)." -ForegroundColor Yellow
        return
    }

    Write-Host "[DEFENDER] Dang quet: $(Split-Path -Leaf $fullPath)..." -ForegroundColor Cyan
    $scanOut = (& $mp -Scan -ScanType 3 -File $fullPath -DisableRemediation 2>&1 | Out-String)
    $code = $LASTEXITCODE
    if ($code -eq 0) {
        Write-Host "[DEFENDER] PASS (0 moi de doa): $(Split-Path -Leaf $fullPath)" -ForegroundColor Green
    } elseif ($scanOut -match "CmdTool:\s*Failed|0x80004005|0x80508023|disabled|passive") {
        Write-Host "[DEFENDER] Bo qua: Windows Defender dang tat / che do Passive (may dang dung AV khac nhu Kaspersky). Chi tiet: $($scanOut.Trim())" -ForegroundColor Yellow
    } elseif ($code -eq 2) {
        Write-Host $scanOut -ForegroundColor Red
        throw "[DEFENDER] PHAT HIEN CANH BAO VIRUS / FALSE POSITIVE tren $fullPath!"
    } else {
        Write-Host "[DEFENDER] Khong the quet (ma thoat $code): $($scanOut.Trim())" -ForegroundColor Yellow
    }
}

if ($ListCerts) {
    Get-ValidCodeSignCerts | Select-Object FriendlyName, Subject, Thumbprint, NotAfter | Format-Table -AutoSize
    exit 0
}

if ($VerifyOnly) {
    foreach ($fp in $FilePath) {
        $sig = Get-AuthenticodeSignature -FilePath $fp
        $tp = if ($sig.SignerCertificate) { $sig.SignerCertificate.Thumbprint } else { "NONE" }
        $ts = if ($sig.TimeStamperCertificate) { $sig.TimeStamperCertificate.Subject } else { "NONE" }
        Write-Host "[CHECK] $(Split-Path -Leaf $fp) | Status=$($sig.Status) | Thumbprint=$tp | Timestamp=$ts"
    }
    exit 0
}

if ($DefenderScan) {
    foreach ($fp in $FilePath) {
        Invoke-DefenderScanFile -TargetPath $fp
    }
    exit 0
}

if ($InitCert) {
    Ensure-CodeSignCert | Out-Null
    if ($FilePath.Count -eq 0) { exit 0 }
}

if ($FilePath.Count -gt 0) {
    $cert = Get-CodeSignCert
    foreach ($fp in $FilePath) {
        Invoke-SignSingleFile -TargetPath $fp -Cert $cert
    }
}
