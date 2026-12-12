#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.2' }

<#
.SYNOPSIS
  Installs a Visual C++ Redistributable silently.

.DESCRIPTION
  Downloads and silently installs the requested VC++ runtime, skipping if
  it is already present (detected via the registry). Architecture is
  auto-detected; ARM64 packages exist only for 14.0 â€" older versions fall
  back to x64.

  Requires administrator elevation because the installer writes to system
  locations.

.PARAMETER Version
  VC++ version to install. One of: 14.0, 12.0, 11.0, 10.0, 9.0, 8.0.
  14.0 covers the unified 2015-2022 runtime.

.PARAMETER DryRun
  Preview the install steps without executing them.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Install-VCRedistributables.ps1 -Version 14.0

.EXAMPLE
  PS> ./Install-VCRedistributables.ps1 -Version 12.0 -DryRun

.LINK
  https://github.com/adnoctem/winkit

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core: supported - silent machine-scope installers.
  SYSTEM-account execution: supported - machine-scope installation.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $true)]
  [ValidateSet('14.0', '12.0', '11.0', '10.0', '9.0', '8.0')]
  [string]
  $Version,

  [Parameter(Mandatory = $false)]
  [switch]
  $DryRun,

  [Parameter(Mandatory = $false)]
  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.2 -Force

# -----------------------------------------------------------------------------

if ($DryRun) {
  # Load the in-box modules this script calls before WhatIf is on. Loading one under WhatIf prints "What if"
  # lines, leaves its aliases undefined, and can break PowerShell 7's proxies for Windows PowerShell modules.
  Import-Module -Name CimCmdlets -ErrorAction SilentlyContinue
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

$ProgressPreference = 'SilentlyContinue'
$_results = New-Object System.Collections.ArrayList

$major = ($Version -split '\.')[0]

$arch = switch ($env:PROCESSOR_ARCHITECTURE) {
  'AMD64' { 'x64' }
  'ARM64' { 'arm64' }
  default { 'x86' }
}
if ($arch -eq 'arm64' -and $major -ne '14') {
  Write-Log -Message "ARM64 not available for VC++ $Version; falling back to x64." -Color Yellow
  $arch = 'x64'
}

# ---- OS compatibility gate ---------------------------------------------------
# 14.0 (the unified 2015-2022 runtime) supports Windows 10 1607 / Server 2016
# (build 14393) and newer; the legacy 12.0/11.0/10.0/9.0/8.0 runtimes support
# Windows 7 / Server 2008 R2 (build 7601) and newer.
$minSupportedBuild = if ($major -eq '14') { 14393 } else { 7601 }
$osInfo = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue
$isServerOs = ($null -ne $osInfo -and [int]$osInfo.ProductType -ge 2)
if ($osInfo -and [int]$osInfo.OperatingSystemSKU -ge 112 -and [int]$osInfo.OperatingSystemSKU -le 115) {
  # Server multi-session editions report as Server but behave like a workstation.
  $isServerOs = $false
}
if ((Get-OSBuildNumber) -lt $minSupportedBuild) {
  $osVersion = Get-OSVersionInfo
  $osLabel = if ($isServerOs) { 'Windows Server' } else { 'Windows' }
  Write-Log -Message "Unsupported OS: VC++ $Version requires $osLabel build $minSupportedBuild or newer (current: $($osVersion.DisplayVersion), build $($osVersion.CurrentBuild))." -Color Red
  Add-OperationResult -Results $_results -Target "VCRedist-$Version" -Source 'VCRedist' -Action 'Validate' -Status 'Failed' -Detail "Unsupported OS - build $($osVersion.CurrentBuild), minimum $minSupportedBuild."
  if ($PassThru -or $DryRun) { $_results }
  exit 1
}

# ---- Already installed? -----------------------------------------------------
$regPath = "HKLM:\SOFTWARE\Microsoft\VisualStudio\$major.0\VC\Runtimes\$arch"
if (Test-Path -LiteralPath $regPath) {
  $installed = (Get-ItemProperty -Path $regPath -Name 'Installed' -ErrorAction SilentlyContinue).Installed
  if ($installed -eq 1) {
    Write-Log -Message "VC++ $Version ($arch) is already installed." -Color Green
    Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Skipped' -Detail 'AlreadyInstalled'
    if ($PassThru -or $DryRun) { $_results }
    exit 0
  }
}

$urls = @{
  '14.0' = @{
    x64   = 'https://aka.ms/vc14/vc_redist.x64.exe'
    x86   = 'https://aka.ms/vc14/vc_redist.x86.exe'
    arm64 = 'https://aka.ms/vc14/vc_redist.arm64.exe'
  }
  '12.0' = @{
    x64 = 'https://download.microsoft.com/download/2/E/6/2E61CFA4-993B-4DD4-91DA-3737CD5CD6E3/vcredist_x64.exe'
    x86 = 'https://download.microsoft.com/download/2/E/6/2E61CFA4-993B-4DD4-91DA-3737CD5CD6E3/vcredist_x86.exe'
  }
  '11.0' = @{
    x64 = 'https://download.microsoft.com/download/1/6/B/16B06F60-3B20-4FF2-B699-5E9B7962F9AE/VSU_4/vcredist_x64.exe'
    x86 = 'https://download.microsoft.com/download/1/6/B/16B06F60-3B20-4FF2-B699-5E9B7962F9AE/VSU_4/vcredist_x86.exe'
  }
  '10.0' = @{
    x64 = 'https://download.microsoft.com/download/A/8/0/A80747C3-41BD-45DF-B505-E9710D2744E0/vcredist_x64.exe'
    x86 = 'https://download.microsoft.com/download/C/6/D/C6D0FD4E-9E53-4897-9B91-836EBA2FA716/vcredist_x86.exe'
  }
  '9.0'  = @{
    x64 = 'https://download.microsoft.com/download/5/D/8/5D8C65CB-C849-4025-8E95-C3966CAFD8AE/vcredist_x64.exe'
    x86 = 'https://download.microsoft.com/download/5/D/8/5D8C65CB-C849-4025-8E95-C3966CAFD8AE/vcredist_x86.exe'
  }
  '8.0'  = @{
    x64 = 'https://download.microsoft.com/download/8/B/4/8B42259F-5D70-43F4-AC2E-4B208FD8D66A/vcredist_x64.EXE'
    x86 = 'https://download.microsoft.com/download/8/B/4/8B42259F-5D70-43F4-AC2E-4B208FD8D66A/vcredist_x86.EXE'
  }
}

$downloadUrl = $urls[$Version][$arch]
if (-not $downloadUrl) {
  Write-Log -Message "No download URL for VC++ $Version ($arch)." -Color Red
  Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Failed' -Detail "No URL for $Version-$arch"
  if ($PassThru -or $DryRun) { $_results }
  exit 1
}

if (-not $PSCmdlet.ShouldProcess("VC++ $Version ($arch)", 'Download, verify and install')) {
  Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Skipped' -Detail 'Not approved'
  if ($PassThru -or $DryRun) { $_results }
  exit 0
}

$work = Join-Path $env:TEMP "vcredist-install-$(New-Guid)"
try {
  $null = New-Item -Path $work -ItemType Directory -ErrorAction Stop
  $installer = Join-Path $work "vcredist_$arch.exe"
  Write-Log -Message "Downloading VC++ $Version ($arch)..." -Color Gray
  Invoke-WebRequest -Uri $downloadUrl -OutFile $installer -UseBasicParsing -ErrorAction Stop
  $signature = Get-AuthenticodeSignature -LiteralPath $installer -ErrorAction Stop
  if ($signature.Status -ne 'Valid' -or
    $signature.SignerCertificate.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) -ne 'Microsoft Corporation') {
    throw 'The downloaded file requires a valid Microsoft Corporation signature.'
  }

  Write-Log -Message "Installing VC++ $Version ($arch)..." -Color Yellow
  $proc = Start-Process -FilePath $installer -ArgumentList '/install', '/quiet', '/norestart' -Wait -PassThru -ErrorAction Stop

  if ($proc.ExitCode -notin @(0, 3010)) {
    Write-Log -Message "  -> VC++ installation failed with exit code $($proc.ExitCode)." -Color Red
    Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Failed' -Detail "Exit code $($proc.ExitCode)"
    exit $proc.ExitCode
  }

  if ($proc.ExitCode -eq 3010) {
    Write-Log -Message "  -> VC++ $Version ($arch) installed; reboot required to complete." -Color Yellow
    Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Completed' -Detail 'Installation requires reboot.'
  }
  else {
    Write-Log -Message "  -> VC++ $Version ($arch) installed successfully." -Color Green
    Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Completed' -Detail 'Installed successfully.'
  }
}
catch {
  Write-Log -Message "  -> FAILED - could not install VC++ ${Version}: $_" -Color Red
  Add-OperationResult -Results $_results -Target "VCRedist-$Version-$arch" -Source 'VCRedist' -Action 'Install' -Status 'Failed' -Detail $_.Exception.Message
}
finally {
  Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}

$_operationLog = Write-OperationResultLog -Results $_results -ScriptName 'Install-VCRedistributables' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_results
}

if (@($_results | Where-Object Status -EQ 'Failed').Count -gt 0) {
  exit 1
}
exit 0
