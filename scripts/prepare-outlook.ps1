#requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$certificateDir = Join-Path $projectRoot 'certs'
$leafPath = Join-Path $certificateDir 'localhost-cert.pem'
$keyPath = Join-Path $certificateDir 'localhost-key.pem'
$caPath = Join-Path $certificateDir 'priority-assistant-local-ca.cer'
$infoPath = Join-Path $certificateDir 'certificate-info.json'
$envPath = Join-Path $projectRoot '.env'

if ((Test-Path -LiteralPath $leafPath) -or (Test-Path -LiteralPath $keyPath)) {
  if (!(Test-Path -LiteralPath $leafPath) -or !(Test-Path -LiteralPath $keyPath) -or !(Test-Path -LiteralPath $caPath)) {
    throw 'Existing certificate files are incomplete. Keep them for inspection; do not overwrite keys automatically.'
  }
  $existing = [Security.Cryptography.X509Certificates.X509Certificate2]::CreateFromPemFile($leafPath, $keyPath)
  if ($existing.NotAfter -lt [DateTime]::Now.AddDays(7)) {
    $existing.Dispose()
    throw 'The existing certificate expires within 7 days. Arrange renewal and remove only its exact prior trust entry before replacing it.'
  }
  $existing.Dispose()
  Write-Host 'Reusing the project certificate. No trust store was changed.'
} else {
  New-Item -ItemType Directory -Path $certificateDir -Force | Out-Null
  # Private server key stays local; the issuing key is never exported and is destroyed below.
  $issuerKey = [Security.Cryptography.RSA]::Create(3072)
  $serverKey = [Security.Cryptography.RSA]::Create(2048)
  $issuer = $null
  $leaf = $null
  try {
    $hash = [Security.Cryptography.HashAlgorithmName]::SHA256
    $padding = [Security.Cryptography.RSASignaturePadding]::Pkcs1
    $issuerRequest = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Priority Assistant Local Development CA', $issuerKey, $hash, $padding)
    $issuerRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509BasicConstraintsExtension]::new($true, $true, 0, $true))
    $issuerRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new([Security.Cryptography.X509Certificates.X509KeyUsageFlags]::KeyCertSign -bor [Security.Cryptography.X509Certificates.X509KeyUsageFlags]::CrlSign, $true))
    $issuerRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509SubjectKeyIdentifierExtension]::new($issuerRequest.PublicKey, $false))
    $notBefore = [DateTimeOffset]::UtcNow.AddMinutes(-5)
    $notAfter = [DateTimeOffset]::UtcNow.AddDays(90)
    $issuer = $issuerRequest.CreateSelfSigned($notBefore, $notAfter.AddDays(1))
    $leafRequest = [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Priority Assistant localhost', $serverKey, $hash, $padding)
    $leafRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509BasicConstraintsExtension]::new($false, $false, 0, $true))
    $leafRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new([Security.Cryptography.X509Certificates.X509KeyUsageFlags]::DigitalSignature -bor [Security.Cryptography.X509Certificates.X509KeyUsageFlags]::KeyEncipherment, $true))
    $eku = [Security.Cryptography.OidCollection]::new()
    [void]$eku.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.1'))
    $leafRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($eku, $true))
    $san = [Security.Cryptography.X509Certificates.SubjectAlternativeNameBuilder]::new()
    $san.AddDnsName('localhost')
    $san.AddIpAddress([Net.IPAddress]::Parse('127.0.0.1'))
    $san.AddIpAddress([Net.IPAddress]::Parse('::1'))
    $leafRequest.CertificateExtensions.Add($san.Build())
    $leafRequest.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509SubjectKeyIdentifierExtension]::new($leafRequest.PublicKey, $false))
    $serial = [Security.Cryptography.RandomNumberGenerator]::GetBytes(16)
    $leaf = $leafRequest.Create($issuer, $notBefore, $notAfter, $serial)
    [IO.File]::WriteAllText($leafPath, $leaf.ExportCertificatePem() + "`n" + $issuer.ExportCertificatePem() + "`n")
    [IO.File]::WriteAllText($keyPath, $serverKey.ExportPkcs8PrivateKeyPem() + "`n")
    [IO.File]::WriteAllBytes($caPath, $issuer.Export([Security.Cryptography.X509Certificates.X509ContentType]::Cert))
    $sha256 = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($issuer.RawData))
    [ordered]@{ subject = $issuer.Subject; thumbprint = $issuer.Thumbprint; sha256 = $sha256; issuerPrivateKeySaved = $false; leafSubject = $leaf.Subject; leafExpiresUtc = $leaf.NotAfter.ToUniversalTime().ToString('o'); dns = @('localhost'); ips = @('127.0.0.1','::1'); trustInstalled = $false } | ConvertTo-Json | Set-Content -LiteralPath $infoPath -Encoding utf8
  } finally {
    if ($leaf) { $leaf.Dispose() }
    if ($issuer) { $issuer.Dispose() }
    $serverKey.Dispose()
    $issuerKey.Dispose()
  }
  Write-Host 'Generated local HTTPS files. The issuing private key was not saved.'
}

if (!(Test-Path -LiteralPath $envPath)) { Copy-Item -LiteralPath (Join-Path $projectRoot '.env.example') -Destination $envPath }
$configuration = Get-Content -LiteralPath $envPath -Raw
foreach ($setting in ([ordered]@{SSL_CERT_FILE='certs/localhost-cert.pem'; SSL_KEY_FILE='certs/localhost-key.pem'}).GetEnumerator()) {
  $expression = '(?m)^' + [Regex]::Escape($setting.Key) + '=.*$'
  if ([Regex]::IsMatch($configuration, $expression)) { $configuration = [Regex]::Replace($configuration, $expression, $setting.Key + '=' + $setting.Value) }
  else { $configuration += "`n$($setting.Key)=$($setting.Value)`n" }
}
[IO.File]::WriteAllText($envPath, $configuration)
$publicCertificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new($caPath)
try {
  Write-Host "Prepared .env for HTTPS. Certificate subject: $($publicCertificate.Subject)"
  Write-Host "SHA-1 thumbprint (Windows store identifier): $($publicCertificate.Thumbprint)"
  Write-Host "Public certificate: $caPath"
  Write-Host 'No certificate has been trusted and no Outlook add-in has been installed.'
  Write-Host 'Next: review the certificate, explicitly approve trust, then run trust-outlook-certificate.ps1.'
} finally { $publicCertificate.Dispose() }
