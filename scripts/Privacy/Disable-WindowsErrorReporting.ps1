#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.4' }

<#
.SYNOPSIS
  Disables Windows Error Reporting and related diagnostic feedback.

.DESCRIPTION
  Applies policy registry values that suppress Windows Error Reporting,
  Watson crash dumps, and related diagnostic feedback prompts. Use -Undo
  to re-enable. WER is useful during diagnostics - this script should be
  applied deliberately, not as a blanket default.

.PARAMETER Undo
  Re-enable Windows Error Reporting and remove the policy values managed
  by this script.

.PARAMETER DryRun
  Preview changes without applying them.

.PARAMETER PassThru
  Return structured operation results.

.EXAMPLE
  PS> ./Disable-WindowsErrorReporting.ps1

.EXAMPLE
  PS> ./Disable-WindowsErrorReporting.ps1 -Undo -DryRun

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
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force

# -----------------------------------------------------------------------------

if ($DryRun) {
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no changes will be applied`n" -Color Yellow
}

$werSettings = @(
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\Windows\Windows Error Reporting'
    Name        = 'Disabled'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable Windows Error Reporting.'
  }
  @{
    Path        = 'HKLM:\Software\Microsoft\Windows\Windows Error Reporting'
    Name        = 'Disabled'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable Windows Error Reporting user override.'
  }
  @{
    Path        = 'HKLM:\Software\Microsoft\Windows\Windows Error Reporting'
    Name        = 'DontShowUI'
    Preferred   = 1
    Default     = $null
    Type        = 'DWord'
    Description = 'Suppress error-reporting UI prompts.'
  }
  @{
    Path        = 'HKLM:\Software\Policies\Microsoft\PCHealth\ErrorReporting'
    Name        = 'DoReport'
    Preferred   = 0
    Default     = $null
    Type        = 'DWord'
    Description = 'Disable PCHealth error reporting.'
  }
)

$targetLabel = if ($Undo) { 'Restoring' } else { 'Applying' }
$anyChanges = $false

$settingProgress = New-OperationProgress -Activity 'WindowsErrorReporting settings' -Id 21
$settingIndex = 0
try {
  foreach ($entry in $werSettings) {
    $settingIndex++
    Write-OperationProgress -Context $settingProgress -Current $settingIndex -Total $werSettings.Count -Status "$settingIndex / $($werSettings.Count) | $($entry.Name)"
    $targetValue = if ($Undo) { $entry.Default } else { $entry.Preferred }

    if ($Undo -and $null -eq $entry.Default) {
      Write-Verbose "$targetLabel WER setting: Remove '$($entry.Name)' - $($entry.Description)"
      if ($DryRun) {
        Write-Log -Message "  -> Would remove $($entry.Path)\$($entry.Name)" -Color Gray
        continue
      }
      $result = Remove-RegistryValue -Path $entry.Path -Name $entry.Name
    }
    else {
      Write-Verbose "$targetLabel WER setting: $($entry.Name) = '$targetValue' - $($entry.Description)"
      if ($DryRun) {
        Write-Log -Message "  -> Would set $($entry.Path)\$($entry.Name) = '$targetValue' ($($entry.Type))" -Color Gray
        continue
      }
      $result = Set-RegistryValue -Path $entry.Path -Name $entry.Name -Value $targetValue -Type $entry.Type
    }

    if ($result) {
      Write-Verbose "$($entry.Name): $($result.Status)"
      if ($result.Status -in @('Created', 'Updated', 'Removed')) { $anyChanges = $true }
    }
    else {
      Write-Log -Message "  -> FAILED - could not process '$($entry.Name)'" -Color Red
    }
  }
}
finally {
  Write-OperationProgress -Context $settingProgress -Completed
}

if ($DryRun) { Write-Log -Message "`nDRY RUN COMPLETE - no changes were made" -Color Yellow }
elseif ($anyChanges) { Write-Log -Message "`nWindows Error Reporting settings have been processed." -Color Green }
else { Write-Log -Message "`nAll registry values were already at the desired target - nothing to do." -Color Green }

$_operationResults = @(ConvertTo-RegistrySettingResult -Settings $werSettings -Undo:$Undo -DryRun:$DryRun)
$_operationLog = Write-OperationResultLog -Results $_operationResults -ScriptName 'Disable-WindowsErrorReporting' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_operationResults
}
