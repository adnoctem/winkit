#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Configures Windows taskbar layout, buttons, search, widgets, and behavior.
.DESCRIPTION
  Applies a curated taskbar profile using winkit registry helpers. The exported
  JSON profile represents each registry value once, including mutually exclusive
  modes such as search display, taskbar icon-only combining, and multi-monitor
  behavior. The Desktop optimizer disables the Windows 11 Widgets weather button.
  The script notifies the signed-in desktop when this policy changes. If weather
  is still visible, sign out and back in to refresh the taskbar.
  Use -Undo to restore known Windows defaults or remove values where the source
  material only provided delete-on-undo behavior. Build-gated settings are
  skipped automatically on unsupported Windows releases.
.PARAMETER Undo
  Restore defaults or remove values managed by this script.
.PARAMETER DryRun
  Preview changes without applying them.
.PARAMETER Instant
  Restart Windows Explorer after applying changes.
.PARAMETER SysPrep
  Mount the default user profile hive and write HKCU-backed taskbar settings
  there instead of HKCU. HKLM policy values still target the live machine hive.
.PARAMETER Config
  JSON file containing setting overrides. Entries match built-in settings by
  Name and can override Preferred or Default values.
.PARAMETER ExportTemplate
  Export the default taskbar settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.
.PARAMETER ExportState
  Export the current taskbar settings as reusable JSON config and exit.
.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.
.PARAMETER PassThru
  Return structured operation results.
.EXAMPLE
  PS> ./Configure-Taskbar.ps1
  Applies the default taskbar profile.
.EXAMPLE
  PS> ./Configure-Taskbar.ps1 -DryRun
  Shows taskbar registry changes without applying them.
.EXAMPLE
  PS> ./Configure-Taskbar.ps1 -Instant
  Applies taskbar settings and restarts Explorer so shell changes are visible.
.EXAMPLE
  PS> ./Configure-Taskbar.ps1 -Undo
  Restores known defaults or removes managed values.
.EXAMPLE
  PS> ./Configure-Taskbar.ps1 -ExportTemplate -ExportPath '.\taskbar.json'
  Exports the default taskbar settings template.
.EXAMPLE
  PS> ./Configure-Taskbar.ps1 -ExportState -ExportPath '.\taskbar-current.json'
  Exports the current taskbar settings to a JSON file.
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
    HelpMessage = 'Restart Windows Explorer after applying changes.'
  )]
  [switch]
  $Instant,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Mount the default user profile hive and write HKCU-backed taskbar settings there.'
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
    HelpMessage = 'Export the default taskbar settings as a JSON config template and exit.'
  )]
  [switch]
  $ExportTemplate,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the current taskbar settings as reusable JSON config and exit.'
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

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

if ($SysPrep -and $Instant) {
  Write-Log -Message '-SysPrep cannot be combined with -Instant.' -Color Red
  exit 1
}

$currentBuild = Get-OSBuildNumber
$regHive = if ($SysPrep) { 'Registry::HKEY_USERS\DefaultUser' } else { 'HKCU:' }
$advancedKey = "$regHive\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced"
$searchKey = "$regHive\Software\Microsoft\Windows\CurrentVersion\Search"
$policyExplorerKey = "$regHive\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer"
$widgetsPolicyManagerKey = 'HKLM:\SOFTWARE\Microsoft\PolicyManager\default\NewsAndInterests\AllowNewsAndInterests'
$widgetsDshKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Dsh'

$taskbarSettings = @(
  @{
    Path        = $advancedKey
    Name        = 'TaskbarAl'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Alignment'
    Description = 'Taskbar alignment: left. Windows centered default is 1.'
  }
  @{
    Path        = $searchKey
    Name        = 'SearchboxTaskbarMode'
    Preferred   = 0
    Default     = 2
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Search'
    Description = 'Taskbar search display mode. 0 hide, 1 icon, 2 box, 3 label.'
  }
  @{
    Path        = $advancedKey
    Name        = 'ShowTaskViewButton'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Buttons'
    Description = 'Hide Task View button.'
  }
  @{
    Path        = $advancedKey
    Name        = 'TaskbarMn'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MaxBuild    = 22621
    Group       = 'Buttons'
    Description = 'Hide Chat / Meet Now button.'
  }
  @{
    Path        = $policyExplorerKey
    Name        = 'HideSCAMeetNow'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MaxBuild    = 22621
    Group       = 'Buttons'
    Description = 'Hide Meet Now policy button.'
  }
  @{
    Path        = $widgetsPolicyManagerKey
    Name        = 'value'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Buttons'
    Description = 'Disable Widgets / News and Interests through PolicyManager.'
  }
  @{
    Path        = $widgetsDshKey
    Name        = 'AllowNewsAndInterests'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Group       = 'Buttons'
    Description = 'Disable the Windows 11 Widgets board and its taskbar weather entry point.'
  }
  @{
    Path        = "$advancedKey\TaskbarDeveloperSettings"
    Name        = 'TaskbarEndTask'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22631
    Group       = 'Behavior'
    Description = 'Show End Task in taskbar context menu.'
  }
  @{
    Path        = $advancedKey
    Name        = 'LastActiveClick'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Behavior'
    Description = 'Enable last active click behavior for grouped apps.'
  }
  @{
    Path        = $advancedKey
    Name        = 'TaskbarGlomLevel'
    Preferred   = 0
    Default     = 0
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Combining'
    Description = 'Main taskbar combining. 0 always combine and hide labels, 1 when full, 2 never.'
  }
  @{
    Path        = $advancedKey
    Name        = 'MMTaskbarGlomLevel'
    Preferred   = 0
    Default     = 0
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'Combining'
    Description = 'Secondary taskbar combining. 0 always combine and hide labels, 1 when full, 2 never.'
  }
  @{
    Path        = $advancedKey
    Name        = 'MMTaskbarMode'
    Preferred   = 1
    Default     = 0
    Type        = 'DWord'
    MinBuild    = 22000
    Group       = 'MultiMonitor'
    Description = 'Multi-monitor taskbar mode. 0 all, 1 main and active, 2 active only.'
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
    $_currentState = Export-RegistrySettingState -Settings $taskbarSettings
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Current taskbar settings exported to: $_exportPath" -Color Green
    }
    else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($ExportTemplate) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }

    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $taskbarSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Default taskbar settings exported to: $_exportPath" -Color Green
    }
    else {
      $taskbarSettings | ConvertTo-FormattedJson -Depth 3
    }
    exit 0
  }

  if ($PSBoundParameters.ContainsKey('Config')) {
    if ([string]::IsNullOrWhiteSpace($Config)) {
      Write-Log -Message '-Config requires a path to a JSON file.' -Color Red
      exit 1
    }

    $_configPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config)
    if (-not (Test-Path -LiteralPath $_configPath)) {
      Write-Log -Message "Config file not found: '$_configPath'" -Color Red
      exit 1
    }

    try {
      $_overrides = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop) -ErrorAction Stop
      if ($_overrides -isnot [array]) { $_overrides = @($_overrides) }
    }
    catch {
      Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red
      exit 1
    }

    Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
    Merge-ObjectArrays -Base $taskbarSettings -Overrides $_overrides
    Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
  }

  $_eligibleSettings = @($taskbarSettings | Where-Object {
      (-not $_.ContainsKey('MinBuild') -or $currentBuild -ge $_.MinBuild) -and
      (-not $_.ContainsKey('MaxBuild') -or $currentBuild -le $_.MaxBuild)
    })
  $_skippedSettings = @($taskbarSettings | Where-Object {
      ($_.ContainsKey('MinBuild') -and $currentBuild -lt $_.MinBuild) -or
      ($_.ContainsKey('MaxBuild') -and $currentBuild -gt $_.MaxBuild)
    })

  foreach ($_entry in $_skippedSettings) {
    Write-Log -Message "Skipping taskbar setting '$($_entry.Name)' on build $currentBuild - $($_entry.Description)" -Color Yellow
  }

  $targetLabel = if ($Undo) { 'Restoring' } else { 'Applying' }
  $anyChanges = $false
  $widgetsPolicyChanged = $false

  $settingProgress = New-OperationProgress -Activity 'Taskbar settings' -Id 21
  $settingIndex = 0
  try {
    foreach ($entry in $_eligibleSettings) {
      $settingIndex++
      Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $_eligibleSettings.Count -Status "$settingIndex / $($_eligibleSettings.Count) | $($entry.Name)"
      $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }

      if ($Undo -and $null -eq $entry.Default) {
        Write-Verbose "$targetLabel taskbar setting: Remove '$($entry.Name)' - $($entry.Description)"
        if ($DryRun) {
          Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray
          continue
        }
        $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
      }
      else {
        Write-Verbose "$targetLabel taskbar setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
        if ($DryRun) {
          Write-Log -Message "  -> Would set $($entry.Path)\$($entry.Name) = '$targetValue' ($($entry.Type))" -Color Gray
          continue
        }
        $result = Set-RegistryValue -Path $entry.Path -Name $entry.Name -Value $targetValue -Type $entry.Type
      }

      if ($result) {
        Write-Verbose "$($entry.Name): $($result.Status)"
        if ($result.Status -in @('Created', 'Updated', 'Removed')) {
          $anyChanges = $true
          if ($entry.Path -eq $widgetsDshKey -and $entry.Name -eq 'AllowNewsAndInterests') {
            $widgetsPolicyChanged = $true
          }
        }
      }
      else {
        Write-Log -Message "  -> FAILED - could not process '$($entry.Name)'" -Color Red
      }
    }
  }
  finally {
    Write-OperationProgress -Context $settingProgress -Completed
  }

  if ($widgetsPolicyChanged -and $currentBuild -ge 22000 -and -not $Instant -and -not $SysPrep -and [Environment]::UserInteractive) {
    try {
      if (-not ('Winkit.TaskbarPolicyNotification' -as [type])) {
        Add-Type -Namespace Winkit -Name TaskbarPolicyNotification -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public static extern System.IntPtr SendMessageTimeout(
    System.IntPtr window, uint message, System.UIntPtr wParam, string area,
    uint flags, uint timeout, out System.UIntPtr result);
'@
      }

      # Broadcast WM_SETTINGCHANGE to the current desktop after applying the Widgets policy.
      $reply = [UIntPtr]::Zero
      $sent = [Winkit.TaskbarPolicyNotification]::SendMessageTimeout(
        [IntPtr]0xffff, 0x001a, [UIntPtr]::Zero, 'Policy', 2, 1000, [ref]$reply
      )
      if ($sent -eq [IntPtr]::Zero) {
        Write-Warning 'Widgets policy was saved. Sign out and back in if the taskbar still shows weather.'
      }
    }
    catch {
      Write-Warning "Widgets policy was saved. Desktop notification failed: $($_.Exception.Message)"
    }
  }

  if ($Instant -and -not $DryRun) {
    Write-Log -Message "`nRestarting Windows Explorer ..." -Color Yellow
    Stop-Process -Name explorer -Force
    Start-Process explorer
    Write-Log -Message '  -> Done - Explorer restarted.' -Color Green
  }
  elseif ($Instant -and $DryRun) {
    Write-Log -Message "`n[DRY RUN] Would restart Windows Explorer." -Color Yellow
  }

  if ($DryRun) {
    Write-Log -Message "`nDRY RUN COMPLETE - no changes were made" -Color Yellow
  }
  elseif ($anyChanges) {
    Write-Log -Message "`nTaskbar settings have been processed." -Color Green
  }
  else {
    Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green
  }
  $_operationResults = @(ConvertTo-RegistrySettingResult -Settings $_eligibleSettings -Undo:$Undo -DryRun:$DryRun)
}
finally {
  if ($mountedHere) {
    Dismount-DefaultUserHive -Confirm:$false -ErrorAction Stop
  }
}

$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-Taskbar' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
