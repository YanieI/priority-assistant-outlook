#requires -Version 7.0
[CmdletBinding()]
param([string]$ApprovedThumbprint)
$ErrorActionPreference = 'Stop'
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$certificatePath = Join-Path $projectRoot 'certs/priority-assistant-local-ca.cer'
if (!(Test-Path -LiteralPath $certificatePath)) { throw 'Run prepare-outlook.ps1 first.' }
$certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new($certificatePath)
try {
  if ($certificate.Subject -ne 'CN=Priority Assistant Local Development CA') { throw 'Unexpected certificate subject.' }
  if ($certificate.NotAfter -lt [DateTime]::Now) { throw 'The certificate has expired.' }
  $thumbprint = $certificate.Thumbprint
  $destination = 'Cert:\CurrentUser\Root\' + $thumbprint
  if (Test-Path -LiteralPath $destination) { Write-Host 'This exact certificate is already trusted for the current Windows user.'; exit 0 }
  Write-Host 'This action adds one local development CA to the current Windows user trusted root store.'
  Write-Host 'It allows the Priority Assistant HTTPS server on this computer to load in Outlook.'
  Write-Host 'It does not change the machine-wide trust store. Do not run it for a certificate you do not trust.'
  Write-Host "Certificate: $($certificate.Subject)"
  Write-Host "Expires: $($certificate.NotAfter.ToString('yyyy-MM-dd HH:mm:ss'))"
  Write-Host "SHA-256: $([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($certificate.RawData)))"
  Write-Host "Expected SHA-1 thumbprint: $thumbprint"
  if (!$ApprovedThumbprint) { $ApprovedThumbprint = Read-Host 'To explicitly approve, paste the full expected SHA-1 thumbprint; otherwise press Enter to cancel' }
  if ($ApprovedThumbprint.Trim().ToUpperInvariant() -ne $thumbprint) { throw 'Trust not approved. No certificate store changes were made.' }
  $certutilPath = Join-Path $env:SystemRoot 'System32/certutil.exe'
  if (!(Test-Path -LiteralPath $certutilPath)) { throw 'The Windows certificate utility was not found. No trust changes were attempted.' }
  & $certutilPath -user -addstore Root $certificatePath | Out-Null
  if ($LASTEXITCODE -ne 0) { throw "Windows certificate import failed (exit code $LASTEXITCODE). Check the exact certificate store entry before retrying." }
  if (!(Test-Path -LiteralPath $destination)) { throw 'The certificate was not found after import.' }
  Write-Host "Trusted this exact certificate: $thumbprint"
  Write-Host 'Next: run start.cmd, then validate https://127.0.0.1:3210/ in your browser without bypassing a TLS warning.'
} finally { $certificate.Dispose() }
