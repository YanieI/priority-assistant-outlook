#requires -Version 5.1
[CmdletBinding()]
param()

# Run under the current Windows user. Keep the existing loopback-only listener
# and normal Windows HTTPS certificate validation.
$ErrorActionPreference = 'Stop'
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$logDirectory = Join-Path $projectRoot '.local'
$mutex = [Threading.Mutex]::new($false, 'Local\PriorityAssistant.Start')
$locked = $false

function Test-AssistantReady {
  try {
    $status = Invoke-RestMethod -Uri 'https://127.0.0.1:3210/api/status' -TimeoutSec 2
    return ($status.https -eq $true -and $status.capabilities.pagedInbox -eq $true -and [bool]$status.version)
  } catch { return $false }
}

try {
  try { $locked = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $locked = $true }
  if (!$locked) { Write-Output 'Priority Assistant startup is already in progress.'; exit 0 }
  [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  if (Test-AssistantReady) { Write-Output 'Priority Assistant is already running.'; exit 0 }
  if (Get-NetTCPConnection -LocalPort 3210 -State Listen -ErrorAction SilentlyContinue) {
    throw 'Port 3210 is occupied but the HTTPS check failed. Run scripts/diagnose-outlook.ps1.'
  }
  if (!(Test-Path -LiteralPath (Join-Path $projectRoot '.env'))) {
    throw 'Missing .env. Run setup-outlook.cmd first.'
  }

  $nodeCommand = Get-Command node.exe -ErrorAction SilentlyContinue
  $candidates = @(
    $(if ($nodeCommand) { $nodeCommand.Source }),
    (Join-Path $env:ProgramFiles 'nodejs\node.exe'),
    (Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe')
  ) | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique
  $nodePath = $null
  foreach ($candidate in $candidates) {
    $major = & $candidate -p 'process.versions.node.split(".")[0]'
    if ($LASTEXITCODE -eq 0 -and [int]$major -ge 22) { $nodePath = $candidate; break }
  }
  if (!$nodePath) { throw 'Node.js 22 or newer was not found. Install Node.js or restore the existing runtime.' }

  New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
  $process = Start-Process -FilePath $nodePath -ArgumentList 'server.mjs' -WorkingDirectory $projectRoot -WindowStyle Hidden -PassThru `
    -RedirectStandardOutput (Join-Path $logDirectory 'service.log') -RedirectStandardError (Join-Path $logDirectory 'service-error.log')
  for ($attempt = 0; $attempt -lt 20; $attempt++) {
    if (Test-AssistantReady) { Write-Output "Priority Assistant is ready at https://127.0.0.1:3210/ (PID $($process.Id))."; exit 0 }
    if ($process.HasExited) { throw 'The service exited during startup. Check .local/service-error.log.' }
    Start-Sleep -Milliseconds 400
  }
  throw 'The service did not pass the HTTPS check. Check .local/service-error.log and the certificate.'
} catch {
  New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
  Add-Content -LiteralPath (Join-Path $logDirectory 'startup.log') -Value ("{0:s} {1}" -f (Get-Date), $_.Exception.Message)
  Write-Error $_
  exit 1
} finally {
  if ($locked) { $mutex.ReleaseMutex() }
  $mutex.Dispose()
}
