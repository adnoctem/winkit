#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Configures Windows notification and suggestion behaviour.

.DESCRIPTION
  Applies registry values that suppress toast notifications, backup
  and account reminders, tile notifications, and suggested content
  delivery. Covers both machine-wide policy and per-user preference
  values.

.PARAMETER Undo
  Restore Windows defaults for the values managed by this script.

.PARAMETER DryRun
  Preview changes without applying them.

.PARAMETER SysPrep
  Mount the default user profile hive and write HKCU-backed notification
  settings there instead of HKCU.

.PARAMETER Config
  JSON file containing setting overrides.

.PARAMETER ExportTemplate
  Export the default notification settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.

.PARAMETER ExportState
  Export the current notification settings as reusable JSON config and exit.

.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Configure-Notifications.ps1

.EXAMPLE
  PS> ./Configure-Notifications.ps1 -DryRun

.EXAMPLE
  PS> ./Configure-Notifications.ps1 -ExportState -ExportPath '.\notifications-current.json'
  Exports the current notification settings to a JSON file.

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

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force

# -----------------------------------------------------------------------------

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

$regHive = if ($SysPrep) { 'Registry::HKEY_USERS\DefaultUser' } else { 'HKCU:' }

$notificationSettings = @(
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\PushNotifications"
    Name        = 'ToastEnabled'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Toast notifications: off (0), on (1).'
  }
  @{
    Path        = "HKLM:\Software\Policies\Microsoft\Windows\CloudContent"
    Name        = 'DisableSoftLanding'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable Windows welcome experience prompts.'
  }
  @{
    Path        = "HKLM:\Software\Policies\Microsoft\Windows\CloudContent"
    Name        = 'DisableWindowsConsumerFeatures'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable consumer feature suggestions.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager"
    Name        = 'SubscribedContent-338389Enabled'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Disable suggested content in Settings.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager"
    Name        = 'SubscribedContent-338393Enabled'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Disable tips and suggestions on the lock screen.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\ContentDeliveryManager"
    Name        = 'SubscribedContent-353696Enabled'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Disable lock screen facts and tips.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\Notifications\Settings"
    Name        = 'NOC_GLOBAL_SETTING_ALLOW_CRITICAL_TOASTS_ABOVE_LOCK'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Disable critical notifications above the lock screen.'
  }
  @{
    Path        = "$regHive\Software\Microsoft\Windows\CurrentVersion\Notifications\Settings\Windows.SystemToast.BackgroundAccess"
    Name        = 'Enabled'
    Preferred   = 0
    Default     = 1
    Type        = 'DWord'
    Description = 'Disable background access toast prompts.'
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
    $_currentState = Export-RegistrySettingState -Settings $notificationSettings
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Current notification settings exported to: $_exportPath" -Color Green
    }
    else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($ExportTemplate) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $notificationSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Default notification settings exported to: $_exportPath" -Color Green
    }
    else { $notificationSettings | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($PSBoundParameters.ContainsKey('Config')) {
    if ([string]::IsNullOrWhiteSpace($Config)) { Write-Log -Message '-Config requires a path to a JSON file.' -Color Red; exit 1 }
    $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
    if (-not (Test-Path -LiteralPath $_configPath)) { Write-Log -Message "Config file not found: '$_configPath'" -Color Red; exit 1 }
    try { $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop; if ($_overrides -isnot [array]) { $_overrides = @($_overrides) } }
    catch { Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red; exit 1 }
    Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
    Merge-ObjectArrays -Base $notificationSettings -Overrides $_overrides
    Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
  }

  $targetLabel = if ($Undo) { 'Restoring' } else { 'Applying' }
  $anyChanges = $false

  $settingProgress = New-OperationProgress -Activity 'Notifications settings' -Id 21
  $settingIndex = 0
  try {
    foreach ($entry in $notificationSettings) {
      $settingIndex++
      Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $notificationSettings.Count -Status "$settingIndex / $($notificationSettings.Count) | $($entry.Name)"
      $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }
      if ($null -eq $targetValue) {
        if ($Undo) { Write-Verbose "$targetLabel notification setting: Remove '$($entry.Name)' - $($entry.Description)" }
        else { Write-Log -Message "Skipping notification setting '$($entry.Name)' - Preferred is null. Enable through JSON config if desired." -Color Gray; continue }
        if ($DryRun) { Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray; continue }
        $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
      }
      else {
        Write-Verbose "$targetLabel notification setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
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
  elseif ($anyChanges) { Write-Log -Message "`nNotification settings have been processed." -Color Green }
  else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }

  $_operationResults = @(ConvertTo-RegistrySettingResult -Settings $notificationSettings -Undo:$Undo -DryRun:$DryRun)
}
finally {
  if ($mountedHere) {
    Dismount-DefaultUserHive -Confirm:$false -ErrorAction Stop
  }
}

$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-Notifications' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
