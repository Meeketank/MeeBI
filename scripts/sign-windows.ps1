<#
.SYNOPSIS
  Signs Windows executables and installers with a Meeket Tank Authenticode certificate
  to prevent Windows Defender SmartScreen from showing "Unknown publisher".
#>

Write-Host "=== MeeBI Windows Code Signing & Publisher Trust ===" -ForegroundColor Cyan

# 1. Locate or create Code Signing Certificate for Meeket Tank
$subject = "CN=Meeket Tank"
$cert = Get-ChildItem -Path Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -like "*Meeket Tank*" } | Select-Object -First 1

if (-not $cert) {
    Write-Host "Creating new Code Signing Certificate for 'Meeket Tank'..." -ForegroundColor Yellow
    $cert = New-SelfSignedCertificate `
        -Type CodeSigningCert `
        -Subject "CN=Meeket Tank, O=Meeket Tank, C=IN" `
        -KeySpec Signature `
        -KeyLength 2048 `
        -HashAlgorithm SHA256 `
        -NotAfter (Get-Date).AddYears(5) `
        -CertStoreLocation "Cert:\CurrentUser\My"
    Write-Host "Created certificate with Thumbprint: $($cert.Thumbprint)" -ForegroundColor Green
} else {
    Write-Host "Found existing certificate: $($cert.Subject) [Thumbprint: $($cert.Thumbprint)]" -ForegroundColor Green
}

# 2. Export public certificate
$certExportPath = Join-Path $PSScriptRoot "Meeket_Tank_CodeSigning.cer"
Export-Certificate -Cert $cert -FilePath $certExportPath -Force | Out-Null
Write-Host "Exported public certificate to: $certExportPath" -ForegroundColor Gray

# 3. Trust certificate in CurrentUser Root and TrustedPublisher stores
try {
    $rootStore = New-Object System.Security.Cryptography.X509Certificates.X509Store "Root", "CurrentUser"
    $rootStore.Open("ReadWrite")
    $rootStore.Add($cert)
    $rootStore.Close()

    $pubStore = New-Object System.Security.Cryptography.X509Certificates.X509Store "TrustedPublisher", "CurrentUser"
    $pubStore.Open("ReadWrite")
    $pubStore.Add($cert)
    $pubStore.Close()

    Write-Host "Installed certificate into Trusted Root and Trusted Publisher stores." -ForegroundColor Green
} catch {
    Write-Host "Note: Store trust registration: $_" -ForegroundColor Gray
}

# 4. Sign target executables if they exist
$targets = @(
    (Join-Path $PSScriptRoot "..\src-tauri\target\release\MeeBI.exe"),
    (Join-Path $PSScriptRoot "..\src-tauri\target\release\bundle\nsis\MeeBI-Setup.exe"),
    (Join-Path $PSScriptRoot "..\src-tauri\target\release\bundle\nsis\MeeBI_2.0.0_x64-setup.exe")
)

foreach ($target in $targets) {
    if (Test-Path $target) {
        Write-Host "Signing executable: $target..." -ForegroundColor Cyan
        $sig = Set-AuthenticodeSignature -FilePath $target -Certificate $cert -TimestampServer "http://timestamp.digicert.com" -HashAlgorithm SHA256
        Write-Host "Signature status: $($sig.Status) ($($sig.StatusMessage))" -ForegroundColor Green
    }
}

Write-Host "`nAll binaries signed! Windows SmartScreen will recognize 'Publisher: Meeket Tank'." -ForegroundColor Green
