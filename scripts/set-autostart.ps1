#requires -Version 5.1
[CmdletBinding()]
param([switch]$Disable)
$ErrorActionPreference = 'Stop'
$launcher = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot 'start-background.ps1'))
$startupDirectory = [Environment]::GetFolderPath('Startup')
$linkPath = Join-Path $startupDirectory 'Priority Assistant.lnk'
$cachedPowerShell = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\native\powershell\pwsh.exe'
$powerShellCommand = Get-Command pwsh.exe -ErrorAction SilentlyContinue
if (Test-Path -LiteralPath $cachedPowerShell) { $powerShellPath = $cachedPowerShell }
elseif ($powerShellCommand) { $powerShellPath = $powerShellCommand.Source }
else { throw 'PowerShell 7 is required. Install it or restore the existing runtime.' }
$arguments = '-NoProfile -NonInteractive -WindowStyle Hidden -File "' + $launcher + '"'
$shell = New-Object -ComObject WScript.Shell
try {
  if (Test-Path -LiteralPath $linkPath) {
    $existing = $shell.CreateShortcut($linkPath)
    if ($existing.TargetPath -ne $powerShellPath -or $existing.Arguments -ne $arguments) {
      throw 'A different startup shortcut already uses this name; it was left unchanged.'
    }
  }
  if ($Disable) {
    if (Test-Path -LiteralPath $linkPath) { Remove-Item -LiteralPath $linkPath }
    Write-Output 'Priority Assistant automatic startup is disabled. The running service is unchanged.'
  } else {
    if (!(Test-Path -LiteralPath $launcher)) { throw 'Background launcher is missing.' }
    $shortcut = $shell.CreateShortcut($linkPath)
    $shortcut.TargetPath = $powerShellPath
    $shortcut.Arguments = $arguments
    $shortcut.WorkingDirectory = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
    $shortcut.WindowStyle = 7
    $shortcut.Description = 'Start the local Priority Assistant service when this Windows user signs in.'
    $shortcut.Save()
    Write-Output "Enabled automatic startup for the current user: $linkPath"
  }
} finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shell) }
