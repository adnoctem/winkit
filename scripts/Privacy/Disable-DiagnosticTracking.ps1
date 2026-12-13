#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Disables Windows diagnostic tracking transport and telemetry collection policy.
.DESCRIPTION
  Applies service and policy registry values for the Diagnostic Tracking
  service (DiagTrack), dmwappushsvc, and Windows DataCollection policy. This
  intentionally avoids IFEO debugger/taskkill tricks and does not delete tasks,
  hosts entries, or telemetry files.
.PARAMETER Undo
  Remove values managed by this script.
.PARAMETER DryRun
  Preview changes without applying them.
.PARAMETER Config
  JSON file containing setting overrides. Entries match built-in settings by
  Name and can override Preferred or Default values.
.PARAMETER ExportTemplate
  Export the default diagnostic tracking settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.
.PARAMETER ExportState
  Export the current diagnostic tracking settings as reusable JSON config and exit.
.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.
.PARAMETER PassThru
  Return structured operation results.
.EXAMPLE
  PS> ./Disable-DiagnosticTracking.ps1
  Applies diagnostic tracking service and telemetry policy values.
.EXAMPLE
  PS> ./Disable-DiagnosticTracking.ps1 -DryRun
  Previews diagnostic tracking changes without writing registry values.
.EXAMPLE
  PS> ./Disable-DiagnosticTracking.ps1 -Undo
  Removes diagnostic tracking values managed by this script.
.EXAMPLE
  PS> ./Disable-DiagnosticTracking.ps1 -ExportTemplate -ExportPath '.\diagnostic-tracking.json'
  Exports the default diagnostic tracking profile.
.EXAMPLE
  PS> ./Disable-DiagnosticTracking.ps1 -ExportState -ExportPath '.\diagnostic-tracking-current.json'
  Exports the current diagnostic tracking settings to a JSON file.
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
    HelpMessage = 'Export the default diagnostic tracking settings as a JSON config template and exit.'
  )]
  [switch]
  $ExportTemplate,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the current diagnostic tracking settings as reusable JSON config and exit.'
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

$diagnosticSettings = @(
  @{
    Path        = 'HKLM:\SYSTEM\CurrentControlSet\Services\DiagTrack'
    Name        = 'Start'
    Preferred   = 4
    Default     = $null
    Type        = 'DWord'
    Group       = 'Services'
    Description = 'Disable Diagnostic Tracking service (DiagTrack).'
  }
  @{
    Path        = 'HKLM:\SYSTEM\CurrentControlSet\Services\dmwappushsvc'
    Name        = 'Start'
    Preferred   = 4
    Default     = $null
    Type        = 'DWord'
    Group       = 'Services'
    Description = 'Disable dmwappushsvc telemetry service.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\DataCollection'
    Name        = 'AllowTelemetry'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'DataCollection'
    Description = 'Set telemetry collection to Security/Off where supported.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection'
    Name        = 'AllowTelemetry'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'DataCollection'
    Description = 'Set policy telemetry collection to Security/Off where supported.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\DataCollection'
    Name        = 'MaxTelemetryAllowed'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'DataCollection'
    Description = 'Set maximum telemetry allowed to zero.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\SQMClient\Windows'
    Name        = 'CEIPEnable'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'CustomerExperience'
    Description = 'Disable Windows Customer Experience Improvement Program.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Microsoft\SQMClient\Windows'
    Name        = 'CEIPEnable'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'CustomerExperience'
    Description = 'Disable local CEIP preference.'
  }
)

if ($ExportState) {
  if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportState.' -Color Red; exit 1 }
  if ($ExportTemplate) { Write-Log -Message '-ExportTemplate cannot be combined with -ExportState.' -Color Red; exit 1 }
  if ($Undo) { Write-Log -Message '-Undo cannot be combined with -ExportState.' -Color Red; exit 1 }
  $_currentState = Export-RegistrySettingState -Settings $diagnosticSettings
  if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
    $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
    $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
    Write-Log -Message "Current diagnostic tracking settings exported to: $_exportPath" -Color Green
  }
  else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
  exit 0
}

if ($ExportTemplate) {
  if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
  if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
    $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
    $diagnosticSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
    Write-Log -Message "Default diagnostic tracking settings exported to: $_exportPath" -Color Green
  }
  else { $diagnosticSettings | ConvertTo-FormattedJson -Depth 3 }
  exit 0
}

if ($PSBoundParameters.ContainsKey('Config')) {
  if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
  $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
  if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
  try { $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop; if ($_overrides -isnot [array]) { $_overrides = @($_overrides) } }
  catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
  Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
  Merge-ObjectArrays -Base $diagnosticSettings -Overrides $_overrides
  Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
}

$targetLabel = if ($Undo) { 'Removing' } else { 'Applying' }
$anyChanges = $false
$settingProgress = New-OperationProgress -Activity 'DiagnosticTracking settings' -Id 21
$settingIndex = 0
try {
  foreach ($entry in $diagnosticSettings) {
    $settingIndex++
    Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $diagnosticSettings.Count -Status "$settingIndex / $($diagnosticSettings.Count) | $($entry.Name)"
    $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
    if ($Undo -and $null -eq $entry.Default) {
      Write-Verbose "$targetLabel diagnostic tracking setting: Remove '$($entry.Name)' - $($entry.Description)"
      if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray; continue }
      $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
    }
    else {
      Write-Verbose "$targetLabel diagnostic tracking setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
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
elseif ($anyChanges) { Write-Log -Message "`nDiagnostic tracking settings have been processed. Restart Windows for service start changes to take effect." -Color Green }
else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }
$_operationResults = @(ConvertTo-RegistrySettingResult -Settings $diagnosticSettings -Undo:$Undo -DryRun:$DryRun)
$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Disable-DiagnosticTracking' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
