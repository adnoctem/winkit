#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.2' }

<#
.SYNOPSIS
  Configures Windows setting sync policies.

.DESCRIPTION
  Applies machine-wide policy registry values that control Windows
  setting synchronisation. Covers the overall sync toggle and
  individual sync categories (app data, browser data, themes,
  passwords, language preferences).

  Keep separate from privacy and notification scripts because sync
  behaviour is often site-policy dependent and benefits from being
  managed independently.

.PARAMETER Undo
  Restore Windows defaults for the values managed by this script.

.PARAMETER DryRun
  Preview changes without applying them.

.PARAMETER Config
  JSON file containing setting overrides.

.PARAMETER ExportTemplate
  Export the default setting sync policy as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.

.PARAMETER ExportState
  Export the current setting sync policy as reusable JSON config and exit.

.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Configure-SettingSync.ps1

.EXAMPLE
  PS> ./Configure-SettingSync.ps1 -DryRun

.EXAMPLE
  PS> ./Configure-SettingSync.ps1 -ExportState -ExportPath '.\setting-sync-current.json'
  Exports the current setting sync policy to a JSON file.

.LINK
  https://github.com/adnoctem/winkit

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $false)]
  [switch]
  $Undo,

  [Parameter(Mandatory = $false)]
  [switch]
  $DryRun,

  [Parameter(Mandatory = $false)]
  [string]
  $Config,

  [Parameter(Mandatory = $false)]
  [switch]
  $ExportTemplate,

  [Parameter(Mandatory = $false)]
  [switch]
  $ExportState,

  [Parameter(Mandatory = $false)]
  [string]
  $ExportPath,

  [Parameter(Mandatory = $false)]
  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.2 -Force

# -----------------------------------------------------------------------------

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

$syncSettings = @(
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable Windows setting sync. (2 = disabled)'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableSettingSyncUserOverride'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Description = 'Prevent users from re-enabling setting sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableAppSyncSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable app data sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableApplicationSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable application setting sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableCredentialsSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable credential/password sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableDesktopThemeSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable theme/desktop sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableStartLayoutSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable Start layout sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableWebBrowserSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable web browser data sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableLanguageSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable language preference sync.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\SettingSync'
    Name        = 'DisableWindowsSettingSync'
    Preferred   = 2
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable Windows setting sync (broad).'
  }
)

if ($ExportState) {
  if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportState.' -Color Red; exit 1 }
  if ($ExportTemplate) { Write-Log -Message '-ExportTemplate cannot be combined with -ExportState.' -Color Red; exit 1 }
  if ($Undo) { Write-Log -Message '-Undo cannot be combined with -ExportState.' -Color Red; exit 1 }
  $_currentState = Export-RegistrySettingState -Settings $syncSettings
  if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
    $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
    $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
    Write-Log -Message "Current setting sync policy exported to: $_exportPath" -Color Green
  }
  else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
  exit 0
}

if ($ExportTemplate) {
  if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
  if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
    $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
    $syncSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
    Write-Log -Message "Default setting sync policy exported to: $_exportPath" -Color Green
  }
  else { $syncSettings | ConvertTo-FormattedJson -Depth 3 }
  exit 0
}

if ($PSBoundParameters.ContainsKey('Config')) {
  if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
  $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
  if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
  try { $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop; if ($_overrides -isnot [array]) { $_overrides = @($_overrides) } }
  catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
  Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
  Merge-ObjectArrays -Base $syncSettings -Overrides $_overrides
  Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
}

$targetLabel = if ($Undo) { 'Restoring' } else { 'Applying' }
$anyChanges = $false

$settingProgress = New-OperationProgress -Activity 'SettingSync settings' -Id 21
$settingIndex = 0
try {
  foreach ($entry in $syncSettings) {
    $settingIndex++
    Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $syncSettings.Count -Status "$settingIndex / $($syncSettings.Count) | $($entry.Name)"
    $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
    if ($null -eq $targetValue) {
      if ($Undo) { Write-Verbose "$targetLabel setting sync policy: Remove '$($entry.Name)' - $($entry.Description)" }
      else { Write-Log -Message "Skipping setting sync policy '$($entry.Name)' - Preferred is null. Enable through JSON config if desired." -Color Gray; continue }
      if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray; continue }
      $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
    }
    else {
      Write-Verbose "$targetLabel setting sync policy: $($entry.Name) = '$targetValue' - $($entry.Description)"
      if ($DryRun) { Write-Log -Message "  -> Would set $($entry.Path)\$($entry.Name) = '$targetValue' ($($entry.Type))" -Color Gray; continue }
      $result = Set-RegistryValue -Path $entry.Path -Name $entry.Name -Value $targetValue -Type $entry.Type
    }
    if ($result) {
      Write-Verbose "$($entry.Name): $($result.Status)"
      if ($result.Status -in @('Created', 'Updated', 'Removed')) {
        $anyChanges = $true
      }
    }
    else { Write-Log -Message "  -> FAILED - could not process '$($entry.Name)'" -Color Red }
  }
}
finally {
  Write-OperationProgress -Context $settingProgress -Completed
}

if ($DryRun) { Write-Log -Message "`nDRY RUN COMPLETE - no changes were made" -Color Yellow }
elseif ($anyChanges) { Write-Log -Message "`nSetting sync policy has been processed." -Color Green }
else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }

$_operationResults = @(ConvertTo-RegistrySettingResult -Settings $syncSettings -Undo:$Undo -DryRun:$DryRun)
$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-SettingSync' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
