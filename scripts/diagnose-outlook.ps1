#requires -Version 7.0
[CmdletBinding()]
param([switch]$SkipEndpoint)
$ErrorActionPreference = 'Stop'
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$issues = [Collections.Generic.List[string]]::new()
$envPath = Join-Path $projectRoot '.env'
$configuration = @{}
if (Test-Path -LiteralPath $envPath) {
  foreach ($line in (Get-Content -LiteralPath $envPath)) {
    if ($line -match '^\s*([A-Z_][A-Z0-9_]*)\s*=\s*(.*?)\s*$') {
      $value = $Matches[2].Trim()
      if (($value.StartsWith('"') -and $value.EndsWith('"')) -or ($value.StartsWith("'") -and $value.EndsWith("'"))) { $value = $value.Substring(1, $value.Length - 2) }
      $configuration[$Matches[1]] = $value
    }
  }
} else { $issues.Add('Missing .env. Run setup-outlook.cmd first.') }
Write-Host 'Priority Assistant / Outlook web local readiness'
Write-Host 'No credentials, tokens or mail contents are printed by this check.'

try {
  [xml]$manifest = Get-Content -LiteralPath (Join-Path $projectRoot 'manifest.xml') -Raw
  $source = $manifest.SelectSingleNode('//*[local-name()="SourceLocation"]')
  $sourceUrl = [uri]$source.DefaultValue
  if ($sourceUrl.Scheme -ne 'https' -or $sourceUrl.Host -ne '127.0.0.1' -or $sourceUrl.Port -ne 3210 -or $sourceUrl.Query -ne '?host=outlook') { throw 'Unexpected task pane URL. Update the manifest and service together.' }
  if ($configuration.PORT -and $configuration.PORT -ne '3210') { $issues.Add('PORT differs from the manifest port 3210.') }
  Write-Host 'PASS: XML is parseable and the task pane URL is https://127.0.0.1:3210/?host=outlook.'
} catch { $issues.Add('Manifest check failed: ' + $_.Exception.Message) }

if (!$configuration.SSL_CERT_FILE -or !$configuration.SSL_KEY_FILE) {
  $issues.Add('TLS file paths are not configured. Run setup-outlook.cmd.')
} else {
  $leaf = $null
  try {
    $leafPath = [IO.Path]::GetFullPath($configuration.SSL_CERT_FILE, $projectRoot)
    $keyPath = [IO.Path]::GetFullPath($configuration.SSL_KEY_FILE, $projectRoot)
    $leaf = [Security.Cryptography.X509Certificates.X509Certificate2]::CreateFromPemFile($leafPath, $keyPath)
    if ($leaf.NotAfter -le [DateTime]::Now -or $leaf.NotBefore -gt [DateTime]::Now) { throw 'The server certificate is not currently valid.' }
    $san = $leaf.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.17' }
    if (!$san -or $san.Format($false) -notmatch '127\.0\.0\.1') { throw 'The server certificate must contain IP SAN 127.0.0.1.' }
    Write-Host "PASS: TLS key matches its certificate; expires $($leaf.NotAfter.ToString('yyyy-MM-dd HH:mm:ss'))."
    $chain = [Security.Cryptography.X509Certificates.X509Chain]::new()
    try {
      $chain.ChainPolicy.RevocationMode = [Security.Cryptography.X509Certificates.X509RevocationMode]::NoCheck
      $chain.ChainPolicy.DisableCertificateDownloads = $true
      $caPath = Join-Path $projectRoot 'certs/priority-assistant-local-ca.cer'
      $ca = $null
      try {
        if (Test-Path -LiteralPath $caPath) {
          $ca = [Security.Cryptography.X509Certificates.X509Certificate2]::new($caPath)
          [void]$chain.ChainPolicy.ExtraStore.Add($ca)
          Write-Host "Local CA SHA-1 identifier: $($ca.Thumbprint)"
          Write-Host "Local CA SHA-256: $([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($ca.RawData)))"
        }
        if ($chain.Build($leaf)) { Write-Host 'PASS: Windows trusts the server certificate chain.' }
        else { $issues.Add('Windows does not trust the TLS chain. Review and explicitly approve scripts/trust-outlook-certificate.ps1 before sideloading.') }
      } finally { if ($ca) { $ca.Dispose() } }
    } finally { $chain.Dispose() }
  } catch { $issues.Add('TLS file check failed: ' + $_.Exception.Message) }
  finally { if ($leaf) { $leaf.Dispose() } }
}

if ($SkipEndpoint) { Write-Host 'SKIPPED: live HTTPS endpoint (requested with -SkipEndpoint).' }
else {
  try {
    # Uses normal Windows certificate validation. No SkipCertificateCheck or custom trust bypass.
    $status = Invoke-RestMethod -Uri 'https://127.0.0.1:3210/api/status' -TimeoutSec 8
    if (!$status.https) { throw 'Server reports HTTPS disabled.' }
    Write-Host 'PASS: the live service answers through normally validated HTTPS.'
    Write-Host "Model API configured: $([bool]$status.model.configured); mailbox app configured: $([bool]$status.mail.configured); Graph connected: $([bool]$status.mail.connected)."
  } catch { $issues.Add('Live HTTPS check failed. Ensure the certificate is trusted and start.cmd is running. ' + $_.Exception.Message) }
}

$modelPresent = [bool]($configuration.MODEL_BASE_URL -and $configuration.MODEL_NAME -and $configuration.MODEL_API_KEY)
$mailPresent = [bool]$configuration.CLIENT_ID
Write-Host ".env model fields present: $modelPresent; optional Graph client ID present: $mailPresent. Values are not displayed."
Write-Host 'Opening a current Outlook mail uses Office.js ReadItem. Graph app registration is for inbox-wide access.'
Write-Host 'A configured API still needs a successful connection test. These checks do not confirm Outlook installation.'
if ($issues.Count) {
  foreach ($issue in $issues) { Write-Host "ACTION: $issue" }
  exit 2
}
Write-Host 'Local checks passed. Complete the Outlook web file sideload and verify current-mail reading in the task pane.'
