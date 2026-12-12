#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.1' }

<#
.SYNOPSIS
  Configures Windows visual appearance: theme mode, transparency, and animations.

.DESCRIPTION
  Applies registry values that control the Windows visual appearance -
  dark/light app and system mode, transparency effects, and animation
  behaviour. These are per-user settings persisted under HKCU.

  Use -SysPrep to write to the default user profile hive so new user
  profiles inherit the configured appearance defaults.

.PARAMETER Undo
  Restore Windows defaults for the values managed by this script.

.PARAMETER DryRun
  Preview changes without applying them.

.PARAMETER SysPrep
  Mount the default user profile hive and write HKCU-backed appearance
  settings there instead of HKCU.

.PARAMETER Config
  JSON file containing setting overrides. Entries match built-in settings by
  Name and can override Preferred or Default values.

.PARAMETER ExportTemplate
  Export the default appearance settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.

.PARAMETER ExportState
  Export the current appearance settings as reusable JSON config and exit.

.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Configure-Appearance.ps1

.EXAMPLE
  PS> ./Configure-Appearance.ps1 -SysPrep -DryRun

.EXAMPLE
  PS> ./Configure-Appearance.ps1 -ExportState -ExportPath '.\appearance-settings-current.json'
  Exports the current appearance settings to a JSON file.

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
  [switch]
  $SysPrep,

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

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.1 -Force

# -----------------------------------------------------------------------------

# Elevation guard: -SysPrep mounts the default user hive (requires admin)
if ($SysPrep -and -not (Test-Elevation)) {
  Write-Error '-SysPrep requires administrator privileges. Run elevated or omit -SysPrep for current-user only.'
  exit 1
}

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

$regHive = if ($SysPrep) { 'Registry::HKEY_USERS\DefaultUser' } else { 'HKCU:' }

$appearanceSettings = @(
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
    Name        = 'AppsUseLightTheme'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'App mode: dark (0), light (1).'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
    Name        = 'SystemUsesLightTheme'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'System mode: dark (0), light (1).'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
    Name        = 'EnableTransparency'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Transparency effects: off (0), on (1).'
  }
  @{
    Path        = "$regHive\Control Panel\Desktop\WindowMetrics"
    Name        = 'MinAnimate'
    Preferred   = 0
    Default     = 1
    Type        = 'String'
    Description = 'Window animation effects: off (0), on (1).'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced"
    Name        = 'TaskbarAnimations'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Taskbar animations: off (0), on (1).'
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
    $_currentState = Export-RegistrySettingState -Settings $appearanceSettings
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Current appearance settings exported to: $_exportPath" -Color Green
    }
    else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($ExportTemplate) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $appearanceSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Default appearance settings exported to: $_exportPath" -Color Green
    }
    else { $appearanceSettings | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($PSBoundParameters.ContainsKey('Config')) {
    if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
    $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
    if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
    try { $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop; if ($_overrides -isnot [array]) { $_overrides = @($_overrides) } }
    catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
    Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
    Merge-ObjectArrays -Base $appearanceSettings -Overrides $_overrides
    Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
  }

  $targetLabel = if ($Undo) { 'Restoring' } else { 'Applying' }
  $anyChanges = $false

  $settingProgress = New-OperationProgress -Activity 'Appearance settings' -Id 21
  $settingIndex = 0
  try {
    foreach ($entry in $appearanceSettings) {
      $settingIndex++
      Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $appearanceSettings.Count -Status "$settingIndex / $($appearanceSettings.Count) | $($entry.Name)"
      $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
      if ($null -eq $targetValue) {
        if ($Undo) { Write-Verbose "$targetLabel appearance setting: Remove '$($entry.Name)' - $($entry.Description)" }
        else { Write-Log -Message "Skipping appearance setting '$($entry.Name)' - Preferred is null. Enable through JSON config if desired." -Color Gray; continue }
        if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray; continue }
        $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
      }
      else {
        Write-Verbose "$targetLabel appearance setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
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
  elseif ($anyChanges) { Write-Log -Message "`nAppearance settings have been processed." -Color Green }
  else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }

  $_operationResults = @(ConvertTo-RegistrySettingResult -Settings $appearanceSettings -Undo:$Undo -DryRun:$DryRun)
}
finally {
  if ($mountedHere) {
    Dismount-DefaultUserHive -Confirm:$false -ErrorAction Stop
  }
}

$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-Appearance' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
