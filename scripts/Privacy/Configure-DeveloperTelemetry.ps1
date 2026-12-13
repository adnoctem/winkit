#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Configures developer and workstation telemetry policy defaults.
.DESCRIPTION
  Applies telemetry and feedback policy defaults for Office 16.0 and Visual
  Studio, with optional vendor/workstation preference entries exported but
  disabled by default. Optional entries use Preferred = null so the default run
  only manages conservative policy values unless a JSON config opts into more.
.PARAMETER Undo
  Remove values managed by this script.
.PARAMETER DryRun
  Preview changes without applying them.
.PARAMETER SysPrep
  Mount the default user profile hive and write HKCU-backed telemetry settings
  there instead of HKCU. HKLM policy values still target the live machine hive.
.PARAMETER Config
  JSON file containing setting overrides. Entries match built-in settings by
  Name and can override Preferred or Default values.
.PARAMETER ExportTemplate
  Export the default developer telemetry settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.
.PARAMETER ExportState
  Export the current developer telemetry settings as reusable JSON config and exit.
.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.
.PARAMETER PassThru
  Return structured operation results.
.EXAMPLE
  PS> ./Configure-DeveloperTelemetry.ps1
  Applies the default Office and Visual Studio telemetry policy profile.
.EXAMPLE
  PS> ./Configure-DeveloperTelemetry.ps1 -DryRun
  Previews developer telemetry policy changes without writing registry values.
.EXAMPLE
  PS> ./Configure-DeveloperTelemetry.ps1 -SysPrep
  Writes HKCU-backed Office/Visual Studio defaults to the default user profile hive.
.EXAMPLE
  PS> ./Configure-DeveloperTelemetry.ps1 -ExportTemplate -ExportPath '.\developer-telemetry.json'
  Exports the full profile, including optional NVIDIA and preference entries.
.EXAMPLE
  PS> ./Configure-DeveloperTelemetry.ps1 -ExportState -ExportPath '.\developer-telemetry-current.json'
  Exports the current developer telemetry settings to a JSON file.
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
    HelpMessage = 'Mount the default user profile hive and write HKCU-backed telemetry settings there.'
  )]
  [switch]
  $SysPrep,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'JSON file containing setting overrides.'
  )]
  [string]
  $Config,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the default developer telemetry settings as a JSON config template and exit.'
  )]
  [switch]
  $ExportTemplate,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the current developer telemetry settings as reusable JSON config and exit.'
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

$regHive = if ($SysPrep) { 'Registry::HKEY_USERS\DefaultUser' } else { 'HKCU:' }

$developerSettings = @(
  @{
    Path        = "$regHive\SOFTWARE\Policies\Microsoft\Office\16.0\OSM"
    Name        = 'EnableLogging'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'OfficePolicy'
    Description = 'Disable Office 16.0 OSM logging policy.'
  }
  @{
    Path        = "$regHive\SOFTWARE\Policies\Microsoft\Office\16.0\OSM"
    Name        = 'EnableUpload'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'OfficePolicy'
    Description = 'Disable Office 16.0 OSM upload policy.'
  }
  @{
    Path        = "$regHive\SOFTWARE\Microsoft\Office\16.0\Common\ClientTelemetry"
    Name        = 'DisableTelemetry'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'OfficePreferenceOptional'
    Description = 'Optional: disable Office client telemetry preference.'
  }
  @{
    Path        = "$regHive\SOFTWARE\Microsoft\Office\16.0\Common\ClientTelemetry"
    Name        = 'VerboseLogging'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'OfficePreferenceOptional'
    Description = 'Optional: disable Office verbose telemetry logging.'
  }
  @{
    Path        = "$regHive\SOFTWARE\Microsoft\Office\16.0\Common\Feedback"
    Name        = 'Enabled'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'OfficePreferenceOptional'
    Description = 'Optional: disable Office feedback.'
  }
  @{
    Path        = "$regHive\SOFTWARE\Microsoft\Office\16.0\Common"
    Name        = 'QMEnable'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'OfficePreferenceOptional'
    Description = 'Optional: disable Office quality monitoring.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\VisualStudio\Feedback'
    Name        = 'DisableFeedbackDialog'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPolicy'
    Description = 'Disable Visual Studio feedback dialog.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\VisualStudio\Feedback'
    Name        = 'DisableEmailInput'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPolicy'
    Description = 'Disable Visual Studio feedback email input.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\VisualStudio\Feedback'
    Name        = 'DisableScreenshotCapture'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPolicy'
    Description = 'Disable Visual Studio feedback screenshot capture.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\VisualStudio\SQM'
    Name        = 'OptIn'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPolicy'
    Description = 'Disable Visual Studio SQM opt-in policy.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\VisualStudio\Telemetry"
    Name        = 'TurnOffSwitch'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPreferenceOptional'
    Description = 'Optional: disable current-user Visual Studio telemetry switch.'
  }
  @{
    Path        = 'HKLM:\Software\Microsoft\VSCommon\16.0\SQM'
    Name        = 'OptIn'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPreferenceOptional'
    Description = 'Optional: disable VSCommon 16.0 SQM opt-in.'
  }
  @{
    Path        = 'HKLM:\Software\Wow6432Node\Microsoft\VSCommon\16.0\SQM'
    Name        = 'OptIn'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'VisualStudioPreferenceOptional'
    Description = 'Optional: disable Wow6432Node VSCommon 16.0 SQM opt-in.'
  }
  @{
    Path        = 'HKLM:\Software\NVIDIA Corporation\Global\FTS'
    Name        = 'EnableRID44231'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'NvidiaOptional'
    Description = 'Optional: disable NVIDIA telemetry RID44231.'
  }
  @{
    Path        = 'HKLM:\Software\NVIDIA Corporation\Global\FTS'
    Name        = 'EnableRID64640'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'NvidiaOptional'
    Description = 'Optional: disable NVIDIA telemetry RID64640.'
  }
  @{
    Path        = 'HKLM:\Software\NVIDIA Corporation\Global\FTS'
    Name        = 'EnableRID66610'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'NvidiaOptional'
    Description = 'Optional: disable NVIDIA telemetry RID66610.'
  }
  @{
    Path        = 'HKLM:\Software\NVIDIA Corporation\NvControlPanel2\Client'
    Name        = 'OptInOrOutPreference'
    Preferred   = $null
    Default     = $null
    Type        = 'DWord'
    Group       = 'NvidiaOptional'
    Description = 'Optional: opt out of NVIDIA Control Panel telemetry.'
  }
)

$mountedHere = $false
if ($WhatIfPreference -and -not $ExportTemplate) {
  $DryRun = $true
}

try {
  if ($SysPrep -and -not $WhatIfPreference -and -not $ExportTemplate) {
    if (-not $PSCmdlet.ShouldProcess('Default user profile', 'Load hive for registry settings')) {
      return
    }

    $mountedHere = Mount-DefaultUserHive -Confirm:$false -ErrorAction Stop
    if (-not $mountedHere) {
      throw 'Could not mount the default user hive.'
    }
  }

  if ($ExportState) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportState.' -Color Red; exit 1 }
    if ($ExportTemplate) { Write-Log -Message '-ExportTemplate cannot be combined with -ExportState.' -Color Red; exit 1 }
    if ($Undo) { Write-Log -Message '-Undo cannot be combined with -ExportState.' -Color Red; exit 1 }
    $_currentState = Export-RegistrySettingState -Settings $developerSettings
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Current developer telemetry settings exported to: $_exportPath" -Color Green
    }
    else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($ExportTemplate) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $developerSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Default developer telemetry settings exported to: $_exportPath" -Color Green
    }
    else { $developerSettings | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($PSBoundParameters.ContainsKey('Config')) {
    if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
    $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
    if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
    try { $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop; if ($_overrides -isnot [array]) { $_overrides = @($_overrides) } }
    catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
    Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
    Merge-ObjectArrays -Base $developerSettings -Overrides $_overrides
    Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
  }

  $targetLabel = if ($Undo) { 'Removing' } else { 'Applying' }
  $anyChanges = $false
  $settingProgress = New-OperationProgress -Activity 'DeveloperTelemetry settings' -Id 21
  $settingIndex = 0
  try {
    foreach ($entry in $developerSettings) {
      $settingIndex++
      Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $developerSettings.Count -Status "$settingIndex / $($developerSettings.Count) | $($entry.Name)"
      $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
      if ($null -eq $targetValue) {
        if ($Undo) { Write-Verbose "$targetLabel developer telemetry setting: Remove '$($entry.Name)' - $($entry.Description)" }
        else { Write-Log -Message "Skipping developer telemetry setting '$($entry.Name)' - Preferred is null. Enable through JSON config if desired." -Color Gray; continue }
        if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray; continue }
        $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
      }
      else {
        Write-Verbose "$targetLabel developer telemetry setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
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
  elseif ($anyChanges) { Write-Log -Message "`nDeveloper telemetry settings have been processed." -Color Green }
  else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }
  $_operationResults = @(ConvertTo-RegistrySettingResult -Settings $developerSettings -Undo:$Undo -DryRun:$DryRun)
}
finally {
  if ($mountedHere) {
    Dismount-DefaultUserHive -Confirm:$false -ErrorAction Stop
  }
}

$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-DeveloperTelemetry' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
