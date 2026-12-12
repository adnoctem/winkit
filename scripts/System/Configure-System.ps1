#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.2' }

<#
.SYNOPSIS
  Configures Windows system, power, storage, accessibility, and shell defaults.
.DESCRIPTION
  Applies a compact system configuration profile using winkit registry helpers.
  This script groups broad system toggles that are too small to justify many
  single-purpose scripts, including power behavior, automatic device encryption,
  accessibility shortcuts, Storage Sense, shell behavior, and pointer defaults.
  Build-gated settings are skipped automatically on unsupported Windows builds.
.PARAMETER Undo
  Restore defaults or remove values managed by this script.
.PARAMETER DryRun
  Preview changes without applying them.
.PARAMETER SysPrep
  Mount the default user profile hive and write HKCU-backed system settings
  there instead of HKCU. HKLM values still target the live machine hive.
.PARAMETER Config
  JSON file containing setting overrides. Entries match built-in settings by
  Name and can override Preferred or Default values.
.PARAMETER ExportTemplate
  Export the default system settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.
.PARAMETER ExportState
  Export the current system settings as reusable JSON config and exit.
.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.
.PARAMETER PassThru
  Return structured operation results.
.EXAMPLE
  PS> ./Configure-System.ps1
  Applies the default system profile.
.EXAMPLE
  PS> ./Configure-System.ps1 -DryRun
  Shows system registry changes without applying them.
.EXAMPLE
  PS> ./Configure-System.ps1 -Undo
  Restores defaults or removes values managed by this script.
.EXAMPLE
  PS> ./Configure-System.ps1 -ExportTemplate -ExportPath '.\system.json'
  Exports the default system settings template.
.EXAMPLE
  PS> ./Configure-System.ps1 -ExportState -ExportPath '.\system-current.json'
  Exports the current system settings to a JSON file.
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
    HelpMessage = 'Restore defaults or remove values managed by this script.'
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
    HelpMessage = 'Mount the default user profile hive and write HKCU-backed system settings there.'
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
    HelpMessage = 'Export the default system settings as a JSON config template and exit.'
  )]
  [switch]
  $ExportTemplate,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the current system settings as reusable JSON config and exit.'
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

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.2 -Force

# -----------------------------------------------------------------------------

if ($DryRun) { $WhatIfPreference = $true; Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow }

$currentBuild = Get-OSBuildNumber
$regHive = if ($SysPrep) { 'Registry::HKEY_USERS\DefaultUser' } else { 'HKCU:' }

$systemSettings = @(
  @{
    Path        = 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power'
    Name        = 'HiberbootEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Power'
    Description = 'Disable Fast Startup.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Power\PowerSettings\f15576e8-98b7-4186-b944-eafa664402d9'
    Name        = 'ACSettingIndex'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Power'
    Description = 'Disable Modern Standby networking on AC power.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Policies\Microsoft\Power\PowerSettings\f15576e8-98b7-4186-b944-eafa664402d9'
    Name        = 'DCSettingIndex'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Power'
    Description = 'Disable Modern Standby networking on battery.'
  }
  @{
    Path        = 'HKLM:\SYSTEM\CurrentControlSet\Control\Power\PowerThrottling'
    Name        = 'PowerThrottlingOff'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 14393
    Group       = 'Power'
    Description = 'Disable CPU PowerThrottling.'
  }
  @{
    Path        = 'HKLM:\SYSTEM\CurrentControlSet\Control\BitLocker'
    Name        = 'PreventDeviceEncryption'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Security'
    Description = 'Disable automatic BitLocker device encryption.'
  }
  @{
    Path        = "$regHive\Control Panel\Accessibility\StickyKeys"
    Name        = 'Flags'
    Preferred   = '506'
    Default     = $null
    Type        = 'String'
    MinBuild    = 26100
    Group       = 'Security'
    Description = 'Disable Sticky Keys keyboard shortcut.'
  }
  @{
    Path        = "$regHive\SOFTWARE\Microsoft\Windows\CurrentVersion\StorageSense\Parameters\StoragePolicy"
    Name        = '01'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Storage'
    Description = 'Disable Storage Sense automatic cleanup.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\CDP"
    Name        = 'DragTrayEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 26200
    Group       = 'Shell'
    Description = 'Disable Drag Tray sharing UI.'
  }
  @{
    Path        = "$regHive\Software\Classes\CLSID\{86ca1aa0-34aa-4e8b-a509-50c905bae2a2}\InprocServer32"
    Name        = ''
    Preferred   = ''
    Default     = $null
    Type        = 'String'
    MinBuild    = 22000
    Group       = 'Shell'
    Description = 'Use classic Windows 10 context menu style.'
  }
  @{
    Path        = "$regHive\Control Panel\Mouse"
    Name        = 'MouseSpeed'
    Preferred   = '0'
    Default     = $null
    Type        = 'String'
    Group       = 'Pointer'
    Description = 'Disable pointer acceleration: speed.'
  }
  @{
    Path        = "$regHive\Control Panel\Mouse"
    Name        = 'MouseThreshold1'
    Preferred   = '0'
    Default     = $null
    Type        = 'String'
    Group       = 'Pointer'
    Description = 'Disable pointer acceleration: threshold 1.'
  }
  @{
    Path        = "$regHive\Control Panel\Mouse"
    Name        = 'MouseThreshold2'
    Preferred   = '0'
    Default     = $null
    Type        = 'String'
    Group       = 'Pointer'
    Description = 'Disable pointer acceleration: threshold 2.'
  }
  @{
    Path        = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\DriverSearching'
    Name        = 'SearchOrderConfig'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Drivers'
    Description = 'Disable automatic driver installation from Windows Update.'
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
    $_currentState = Export-RegistrySettingState -Settings $systemSettings
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Current system settings exported to: $_exportPath" -Color Green
    }
    else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($ExportTemplate) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $systemSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Default system settings exported to: $_exportPath" -Color Green
    }
    else { $systemSettings | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($PSBoundParameters.ContainsKey('Config')) {
    if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
    $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
    if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
    try {
      $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop
      if ($_overrides -isnot [array]) { $_overrides = @($_overrides) }
    }
    catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
    Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
    Merge-ObjectArrays -Base $systemSettings -Overrides $_overrides
    Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
  }

  $_eligibleSettings = @($systemSettings | Where-Object { (-not $_.ContainsKey('MinBuild') -or $currentBuild -ge $_.MinBuild) -and (-not $_.ContainsKey('MaxBuild') -or $currentBuild -le $_.MaxBuild) })
  foreach ($_entry in @($systemSettings | Where-Object { ($_.ContainsKey('MinBuild') -and $currentBuild -lt $_.MinBuild) -or ($_.ContainsKey('MaxBuild') -and $currentBuild -gt $_.MaxBuild) })) {
    Write-Log -Message "Skipping system setting '$($_entry.Name)' on build $currentBuild - $($_entry.Description)" -Color Yellow
  }

  $targetLabel = if ($Undo) { 'Restoring' } else { 'Applying' }
  $anyChanges = $false
  $settingProgress = New-OperationProgress -Activity 'System settings' -Id 21
  $settingIndex = 0
  try {
    foreach ($entry in $_eligibleSettings) {
      $settingIndex++
      Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $_eligibleSettings.Count -Status "$settingIndex / $($_eligibleSettings.Count) | $($entry.Name)"
      $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
      $displayName = if ($entry.Name -eq '') { '(default)' } else { $entry.Name }
      if ($Undo -and $null -eq $entry.Default) {
        Write-Verbose "$targetLabel system setting: Remove '$displayName' - $($entry.Description)"
        if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$displayName" -Color Gray; continue }
        $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
      }
      else {
        Write-Verbose "$targetLabel system setting: $displayName = '$targetValue' - $($entry.Description)"
        if ($DryRun) { Write-Log -Message "  -> Would set $($entry.Path)\$displayName = '$targetValue' ($($entry.Type))" -Color Gray; continue }
        $result = Set-RegistryValue -Path $entry.Path -Name $entry.Name -Value $targetValue -Type $entry.Type
      }
      if ($result) {
        Write-Verbose "$($entry.Name): $($result.Status)"
        if ($result.Status -in @('Created', 'Updated', 'Removed')) {
          $anyChanges = $true
        }
      }
      else { Write-Log -Message "  -> FAILED - could not process '$displayName'" -Color Red }
    }
  }
  finally {
    Write-OperationProgress -Context $settingProgress -Completed
  }

  if ($DryRun) { Write-Log -Message "`nDRY RUN COMPLETE - no changes were made" -Color Yellow }
  elseif ($anyChanges) { Write-Log -Message "`nSystem settings have been processed." -Color Green }
  else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }
  $_operationResults = @(ConvertTo-RegistrySettingResult -Settings $systemSettings -Undo:$Undo -DryRun:$DryRun)
}
finally {
  if ($mountedHere) {
    Dismount-DefaultUserHive -Confirm:$false -ErrorAction Stop
  }
}

$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-System' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
