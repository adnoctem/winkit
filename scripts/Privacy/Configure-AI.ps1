#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.1' }

<#
.SYNOPSIS
  Configures Windows AI-related features to the winkit preferred state.

.DESCRIPTION
  Applies a curated set of registry values that disable or constrain Windows 11
  AI integrations such as Copilot, Recall, Click To Do, Edge AI, Paint AI,
  Notepad AI and the Windows AI service auto-start behavior. Uses the winkit
  registry helpers for idempotent writes. -Undo removes the configured values,
  matching the delete-on-undo behavior documented in the source material.
  -SysPrep mounts the default user profile hive and writes HKCU-backed settings
  there for system imaging scenarios.

.PARAMETER Undo
  Remove the AI policy/configuration values managed by this script.

.PARAMETER DryRun
  Preview changes without applying them.

.PARAMETER SysPrep
  Mount the default user profile hive (C:\Users\Default\NTUSER.DAT) and write
  HKCU-backed settings there instead of HKCU. Machine-wide HKLM settings are
  still written to HKLM. Requires elevation.

.PARAMETER Config
  Path to a JSON file containing an array of setting overrides. Each entry in
  the JSON needs at minimum a "Name" field matching a known registry value;
  "Preferred" and/or "Default" fields replace the corresponding built-in
  values. Entries that do not match any known setting are skipped.

.PARAMETER ExportTemplate
  Export the default AI settings as a JSON config template and exit. Use
  -ExportPath to write it to a file instead of printing to the console.

.PARAMETER ExportState
  Export the current AI settings as reusable JSON config and exit.

.PARAMETER ExportPath
  File path for -ExportTemplate or -ExportState. When omitted, the JSON is
  written to the console.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Configure-AI.ps1
  Applies preferred AI-related Windows policy settings.

.EXAMPLE
  PS> ./Configure-AI.ps1 -Undo
  Removes AI-related policy settings managed by this script.

.EXAMPLE
  PS> ./Configure-AI.ps1 -DryRun
  Shows which registry values would be modified without making any changes.

.EXAMPLE
  PS> ./Configure-AI.ps1 -ExportTemplate -ExportPath '.\ai-settings.json'
  Exports the default AI settings template to .\ai-settings.json and exits.

.EXAMPLE
  PS> ./Configure-AI.ps1 -ExportState -ExportPath '.\ai-settings-current.json'
  Exports the current AI settings to a JSON file.

.EXAMPLE
  PS> ./Configure-AI.ps1 -SysPrep
  Writes HKCU-backed AI settings to the default user profile hive so new users
  inherit them.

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
    HelpMessage = 'Remove the AI policy/configuration values managed by this script.'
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
    HelpMessage = 'Mount the default user profile hive and write HKCU-backed settings there.'
  )]
  [switch]
  $SysPrep,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Path to a JSON config file that overrides individual AI settings.'
  )]
  [string]
  $Config,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the default AI settings as a JSON config template and exit.'
  )]
  [switch]
  $ExportTemplate,

  [Parameter(
    Mandatory = $false,
    HelpMessage = 'Export the current AI settings as reusable JSON config and exit.'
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

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.1 -Force

# -----------------------------------------------------------------------------

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

$currentBuild = Get-OSBuildNumber
$currentUserHive = if ($SysPrep) { 'Registry::HKEY_USERS\DefaultUser' } else { 'HKCU:' }

$aiUserPolicyKey = "$currentUserHive\Software\Policies\Microsoft\Windows\WindowsAI"
$copilotUserExplorerKey = "$currentUserHive\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced"
$copilotUserPolicyKey = "$currentUserHive\Software\Policies\Microsoft\Windows\WindowsCopilot"

$aiMachinePolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsAI'
$aiServiceKey = 'HKLM:\SYSTEM\CurrentControlSet\Services\WSAIFabricSvc'
$copilotMachinePolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsCopilot'
$edgePolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
$notepadPolicyKey = 'HKLM:\SOFTWARE\Policies\WindowsNotepad'
$paintPolicyKey = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Paint'

$aiSettings = @(
  @{
    Path        = $aiServiceKey
    Name        = 'Start'
    Preferred   = 3
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableAISvcAutoStart: Set Windows AI service to manual start'
  }

  @{
    Path        = $aiUserPolicyKey
    Name        = 'DisableClickToDo'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableClickToDo: Disable Click To Do for the current/default user'
  }
  @{
    Path        = $aiMachinePolicyKey
    Name        = 'DisableClickToDo'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableClickToDo: Disable Click To Do machine-wide'
  }

  @{
    Path        = $copilotUserExplorerKey
    Name        = 'ShowCopilotButton'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableCopilot: Hide Copilot button in Explorer/taskbar UI'
  }
  @{
    Path        = $copilotUserPolicyKey
    Name        = 'TurnOffWindowsCopilot'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableCopilot: Turn off Copilot for the current/default user'
  }
  @{
    Path        = $copilotMachinePolicyKey
    Name        = 'TurnOffWindowsCopilot'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableCopilot: Turn off Copilot machine-wide'
  }

  @{
    Path        = $edgePolicyKey
    Name        = 'CopilotCDPPageContext'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable Copilot CDP page context'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'CopilotPageContext'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable Copilot page context'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'HubsSidebarEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable Edge hubs sidebar'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'EdgeEntraCopilotPageContext'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable Entra Copilot page context'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'EdgeHistoryAISearchEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable AI history search'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'ComposeInlineEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable inline compose'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'GenAILocalFoundationalModelSettings'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Restrict local generative AI model settings'
  }
  @{
    Path        = $edgePolicyKey
    Name        = 'NewTabPageBingChatEnabled'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableEdgeAI: Disable Bing Chat on new tab page'
  }

  @{
    Path        = $notepadPolicyKey
    Name        = 'DisableAIFeatures'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableNotepadAI: Disable Notepad AI features'
  }

  @{
    Path        = $paintPolicyKey
    Name        = 'DisableCocreator'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisablePaintAI: Disable Cocreator'
  }
  @{
    Path        = $paintPolicyKey
    Name        = 'DisableGenerativeFill'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisablePaintAI: Disable Generative Fill'
  }
  @{
    Path        = $paintPolicyKey
    Name        = 'DisableImageCreator'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisablePaintAI: Disable Image Creator'
  }
  @{
    Path        = $paintPolicyKey
    Name        = 'DisableGenerativeErase'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisablePaintAI: Disable Generative Erase'
  }
  @{
    Path        = $paintPolicyKey
    Name        = 'DisableRemoveBackground'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisablePaintAI: Disable Remove Background'
  }

  @{
    Path        = $aiUserPolicyKey
    Name        = 'DisableAIDataAnalysis'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableRecall: Disable AI data analysis for the current/default user'
  }
  @{
    Path        = $aiMachinePolicyKey
    Name        = 'DisableAIDataAnalysis'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableRecall: Disable AI data analysis machine-wide'
  }
  @{
    Path        = $aiMachinePolicyKey
    Name        = 'AllowRecallEnablement'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableRecall: Prevent Recall enablement'
  }
  @{
    Path        = $aiMachinePolicyKey
    Name        = 'TurnOffSavingSnapshots'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    MinBuild    = 22621
    Description = 'DisableRecall: Turn off saving snapshots'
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
    $_currentState = Export-RegistrySettingState -Settings $aiSettings
    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $_currentState | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Current AI settings exported to: $_exportPath" -Color Green
    }
    else { $_currentState | ConvertTo-FormattedJson -Depth 3 }
    exit 0
  }

  if ($ExportTemplate) {
    if ($DryRun) { Write-Log -Message '-DryRun cannot be combined with -ExportTemplate.' -Color Red; exit 1 }

    if ($PSBoundParameters.ContainsKey('ExportPath') -and -not [string]::IsNullOrWhiteSpace($ExportPath)) {
      $_exportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExportPath)
      $aiSettings | ConvertTo-FormattedJson -Depth 3 | Out-File -FilePath $_exportPath -Encoding utf8
      Write-Log -Message "Default AI settings exported to: $_exportPath" -Color Green
    }
    else {
      $aiSettings | ConvertTo-FormattedJson -Depth 3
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
      $_jsonContent = Get-Content -LiteralPath $_configPath -Raw -ErrorAction Stop
      $_overrides = ConvertFrom-Json -InputObject $_jsonContent -ErrorAction Stop

      if ($_overrides -isnot [array]) {
        $_overrides = @($_overrides)
      }
    }
    catch {
      Write-Log -Message "Failed to parse config file '$_configPath': $_" -Color Red
      exit 1
    }

    Write-Log -Message "Merging config: $_configPath`n" -Color Yellow
    Merge-ObjectArrays -Base $aiSettings -Overrides $_overrides
    Write-Log -Message "  -> $($_overrides.Count) override(s) processed`n" -Color Gray
  }

  $_eligibleSettings = @($aiSettings | Where-Object {
      (-not $_.ContainsKey('MinBuild') -or $currentBuild -ge $_.MinBuild) -and
      (-not $_.ContainsKey('MaxBuild') -or $currentBuild -le $_.MaxBuild)
    })

  $_skippedSettings = @($aiSettings | Where-Object {
      ($_.ContainsKey('MinBuild') -and $currentBuild -lt $_.MinBuild) -or
      ($_.ContainsKey('MaxBuild') -and $currentBuild -gt $_.MaxBuild)
    })

  foreach ($_entry in $_skippedSettings) {
    Write-Log -Message "Skipping AI setting '$($_entry.Name)' on build $currentBuild - $($_entry.Description)" -Color Yellow
  }

  if ($_eligibleSettings.Count -eq 0) {
    Write-Log -Message "No AI settings apply to Windows build $currentBuild." -Color Yellow
    exit 0
  }

  $targetLabel = if ($Undo) { 'Removing' } else { 'Applying' }
  $anyChanges = $false

  $settingProgress = New-OperationProgress -Activity 'AI settings' -Id 21
  $settingIndex = 0
  try {
    foreach ($entry in $_eligibleSettings) {
      $settingIndex++
      Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $_eligibleSettings.Count -Status "$settingIndex / $($_eligibleSettings.Count) | $($entry.Name)"
      $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }

      if ($Undo -and $null -eq $entry.Default) {
        Write-Verbose "$targetLabel AI setting: Remove '$($entry.Name)' - $($entry.Description)"
        if ($DryRun) {
          Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray
          continue
        }

        $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
      }
      else {
        Write-Verbose "$targetLabel AI setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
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

  if ($DryRun) {
    Write-Log -Message "`nDRY RUN COMPLETE - no changes were made" -Color Yellow
  }
  elseif ($anyChanges) {
    if ($Undo) {
      Write-Log -Message "`nAI settings managed by this script have been removed." -Color Green
    }
    else {
      Write-Log -Message "`nAI settings have been applied." -Color Green
    }

    if ($SysPrep) {
      Write-Log -Message 'HKCU-backed settings were written to the default user profile hive - new user profiles will inherit them.' -Color Yellow
    }
    else {
      Write-Log -Message 'Restart Windows or sign out and back in for all policy changes to take effect.' -Color Yellow
    }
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

$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Configure-AI' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
