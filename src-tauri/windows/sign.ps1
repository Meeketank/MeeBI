# Signs one Windows file (the app or its installer) with MeeBI's code signing certificate.
# Tauri runs this for every file it builds, before it makes the update signature, so the
# signed file is the one that ships and auto-updates keep working.
#
# Two ways to sign, picked by which secrets the build has (see .github/workflows/desktop.yml):
#   1. Azure Artifact Signing (Microsoft's service, formerly Trusted Signing):
#        AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET,
#        AZURE_SIGNING_ENDPOINT, AZURE_SIGNING_ACCOUNT, AZURE_SIGNING_PROFILE
#   2. SSL.com eSigner (an OV or EV certificate kept in SSL.com's cloud):
#        ES_USERNAME, ES_PASSWORD, ES_CREDENTIAL_ID, ES_TOTP_SECRET, CODESIGNTOOL_DIR
# Any failure stops the build, so an unsigned installer is never published as if it were signed.
param([Parameter(Mandatory = $true)][string]$File)

$ErrorActionPreference = 'Stop'
$File = (Resolve-Path -LiteralPath $File).Path
$timestamp = 'http://timestamp.acs.microsoft.com'

if ($env:AZURE_SIGNING_ACCOUNT) {
  Write-Host "Signing $File with Azure Artifact Signing"
  $params = @{
    Endpoint               = $env:AZURE_SIGNING_ENDPOINT
    CodeSigningAccountName = $env:AZURE_SIGNING_ACCOUNT
    CertificateProfileName = $env:AZURE_SIGNING_PROFILE
    Files                  = $File
    FileDigest             = 'SHA256'
    TimestampRfc3161       = $timestamp
    TimestampDigest        = 'SHA256'
  }
  # the module was renamed when the service was; use whichever one the build installed
  if (Get-Command Invoke-ArtifactSigning -ErrorAction SilentlyContinue) {
    Invoke-ArtifactSigning @params
  } else {
    Invoke-TrustedSigning @params
  }
} elseif ($env:ES_USERNAME) {
  Write-Host "Signing $File with SSL.com eSigner"
  Push-Location $env:CODESIGNTOOL_DIR
  try {
    & .\CodeSignTool.bat sign `
      "-username=$env:ES_USERNAME" "-password=$env:ES_PASSWORD" `
      "-credential_id=$env:ES_CREDENTIAL_ID" "-totp_secret=$env:ES_TOTP_SECRET" `
      "-input_file_path=$File" -override
    if ($LASTEXITCODE -ne 0) { throw "CodeSignTool failed with exit code $LASTEXITCODE" }
  } finally {
    Pop-Location
  }
} else {
  throw 'No code signing secrets are set, so there is nothing to sign with.'
}

$sig = Get-AuthenticodeSignature -LiteralPath $File
if ($sig.Status -ne 'Valid') {
  throw "Signing $File did not produce a valid signature: $($sig.Status) $($sig.StatusMessage)"
}
Write-Host "Signed by $($sig.SignerCertificate.Subject)"
