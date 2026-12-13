#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Configures browser policy defaults for Microsoft Edge and optional third-party browsers.
.DESCRIPTION
  Applies browser policy registry values using winkit helpers. The default
  profile configures Microsoft Edge Chromium only. Chrome and Firefox entries
  are exported with Preferred = null so users can opt in through JSON config
  without the default run unexpectedly managing third-party browser policies.
.PARAMETER Undo
  Remove values managed by this script.
.PARAMETER DryRun
  Preview changes without applying them.
.PARAMETER Config
  JSON file containing setting overrides. Entries match built-in settings by
  Name and can override Preferred or Default values.
.PARAMETER ExportTemplate
  Export the default browser policy as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.
.PARAMETER ExportState
  Export the current browser policy as reusable JSON config and exit.
.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.
.PARAMETER PassThru
  Return structured operation results.
.EXAMPLE
  PS> ./Configure-BrowserPolicies.ps1
  Applies the default Microsoft Edge policy profile.
.EXAMPLE
  PS> ./Configure-BrowserPolicies.ps1 -DryRun
  Previews browser policy changes without writing registry values.
.EXAMPLE
  PS> ./Configure-BrowserPolicies.ps1 -Undo
  Removes browser policy values managed by this script.
.EXAMPLE
  PS> ./Configure-BrowserPolicies.ps1 -ExportTemplate -ExportPath '.\browser-policies.json'
  Exports the default policy template, including opt-in Chrome and Firefox entries.
.EXAMPLE
  PS> ./Configure-BrowserPolicies.ps1 -ExportState -ExportPath '.\browser-policies-current.json'
  Exports the current browser policy to a JSON file.
.LINK
  https://github.com/adnoctem/winkit
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(
    Position = 0,
    Mandatory = $false,
    HelpMessage = 'Remove values managed by this script.'
  )]
  [switch]
  $Undo,

  [Parameter(
    Position = 1,
    Mandatory = $false,
    HelpMessage = 'Preview changes without applying them.'
  )]
  [switch]
  $DryRun,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'JSON file containing setting overrides.'
  )]
  [string]
  $Config,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the default browser policy as a JSON config template and exit.'
  )]
  [switch]
  $ExportTemplate,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the current browser policy as reusable JSON config and exit.'
  )]
  [switch]
  $ExportState,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'File path for -ExportTemplate or -ExportState. When omitted, the JSON is written to the console.'
  )]
  [string]
  $ExportPath,

  [Parameter(Mandatory = $false)]
  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force

# -----------------------------------------------------------------------------

if ($DryRun) { $WhatIfPreference = $true; Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow }

$browserSettings = @(
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    Name        = 'BlockThirdPartyCookies'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Group       = 'Edge'
    Description = 'Block third-party cookies in Microsoft Edge.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    Name        = 'AutofillCreditCardEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Edge'
    Description = 'Disable credit card autofill in Microsoft Edge.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    Name        = 'SyncDisabled'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Group       = 'Edge'
    Description = 'Disable Microsoft Edge sync.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    Name        = 'BackgroundModeEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Edge'
    Description = 'Disable Microsoft Edge background mode.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    Name        = 'PersonalizationReportingEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Edge'
    Description = 'Disable Microsoft Edge personalization reporting.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    Name        = 'DiagnosticData'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Edge'
    Description = 'Disable Microsoft Edge diagnostic data.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Google\Chrome'
    Name        = 'ChromeCleanupEnabled'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'ChromeOptional'
    Description = 'Optional: disable Chrome cleanup.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Google\Chrome'
    Name        = 'ChromeCleanupReportingEnabled'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'ChromeOptional'
    Description = 'Optional: disable Chrome cleanup reporting.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Google\Chrome'
    Name        = 'MetricsReportingEnabled'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'ChromeOptional'
    Description = 'Optional: disable Chrome metrics reporting.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Mozilla\Firefox'
    Name        = 'DisableTelemetry'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'FirefoxOptional'
    Description = 'Optional: disable Firefox telemetry.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Mozilla\Firefox'
    Name        = 'DisableDefaultBrowserAgent'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'FirefoxOptional'
    Description = 'Optional: disable Firefox default browser agent.'
  }
)

if ($ExportState) {
  if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportState.' -Color Red; exit 1 }
  if ($ExportTemplate) { Write-Log -Message '-ExportTemplate cannot be combined with -ExportState.' -Color Red; exit 1 }
  if ($Undo) { Write-Log -Message '-Undo cannot be combined with -ExportState.' -Color Red; exit 1 }
  $_currentState = Export-RegistrySettingState -Settings $browserSettings
  if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
    $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
    $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
    Write-Log -Message "Current browser policy settings exported to: $_exportPath" -Color Green
  }
  else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
  exit 0
}

if ($ExportTemplate) {
  if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
  if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
    $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
    $browserSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
    Write-Log -Message "Default browser policy settings exported to: $_exportPath" -Color Green
  }
  else { $browserSettings | ConvertTo-FormattedJson -Depth 3 }
  exit 0
}

if ($PSBoundParameters.ContainsKey('Config')) {
  if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
  $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
  if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
  try { $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop; if ($_overrides -isnot [array]) { $_overrides = @($_overrides) } }
  catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
  Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
  Merge-ObjectArrays -Base $browserSettings -Overrides $_overrides
  Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
}

$targetLabel = if ($Undo) { 'Removing' } else { 'Applying' }
$anyChanges = $false
$settingProgress = New-OperationProgress -Activity 'BrowserPolicies settings' -Id 21
$settingIndex = 0
try {
  foreach ($entry in $browserSettings) {
    $settingIndex++
    Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $browserSettings.Count -Status "$settingIndex / $($browserSettings.Count) | $($entry.Name)"
    $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
    if ($null -eq $targetValue) {
      if ($Undo) { Write-Verbose "$targetLabel browser policy: Remove '$($entry.Name)' - $($entry.Description)" }
      else { Write-Log -Message "Skipping browser policy '$($entry.Name)' - Preferred is null. Enable through JSON config if desired." -Color Gray; continue }
      if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray; continue }
      $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
    }
    else {
      Write-Verbose "$targetLabel browser policy: $($entry.Name) = '$targetValue' - $($entry.Description)"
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
elseif ($anyChanges) { Write-Log -Message "`nBrowser policy settings have been processed." -Color Green }
else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }
$_operationResults = @(
  foreach ($entry in $browserSettings) {
    if (-not $Undo -and $null -eq $entry.Preferred) {
      New-OperationResult -Target "$($entry.Path)\$($entry.Name)" -Source 'Registry' -Action 'SetValue' -Status 'Skipped' -SkippedReason 'NotConfigured'
    }
    else {
      ConvertTo-RegistrySettingResult -Settings $entry -Undo:$Undo -DryRun:$DryRun
    }
  }
)
$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-BrowserPolicies' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
