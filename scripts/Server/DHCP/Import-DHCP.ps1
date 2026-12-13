#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules DhcpServer
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Imports DHCP configuration from an XML file.
.DESCRIPTION
  Includes all scopes by default. Supply ScopeId to select individual IPv4 scopes.
.PARAMETER InputPath
  Existing configuration XML file to import.
.PARAMETER BackupPath
  Directory on the DHCP server for the native pre-import backup.
.PARAMETER ScopeId
  Optional IPv4 scope IDs. The alias Scope is also accepted.
.PARAMETER ComputerName
  Target DHCP server. Defaults to the local computer.
.PARAMETER Leases
  Include DHCP lease data.
.PARAMETER DryRun
  Preview the operation.
.PARAMETER PassThru
  Return an operation result.
.EXAMPLE
  .\Import-DHCP.ps1 -InputPath C:\Exports\dhcp.xml -BackupPath C:\DhcpBackup -WhatIf
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core: Supported with the DHCP Server tools.
  SYSTEM: Requires access to the target DHCP server and files.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $true, Position = 0)]
  [ValidateNotNullOrEmpty()]
  [string]
  $InputPath,

  [Parameter(Position = 1)]
  [string]
  $ComputerName,

  [Parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string]
  $BackupPath,

  [Parameter(Mandatory = $false)]
  [Alias('Scope')]
  [ipaddress[]]
  $ScopeId,

  [switch]
  $Leases,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force

if ($DryRun) {
  $WhatIfPreference = $true
}
if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
  throw "DHCP configuration file not found: $InputPath"
}

$server = if ($ComputerName) { $ComputerName } else { $env:COMPUTERNAME }
$scopeLabel = if ($ScopeId) { $ScopeId -join ', ' } else { 'all scopes' }
$parameters = @{
  File        = $InputPath
  Leases      = $Leases
  ErrorAction = 'Stop'
  BackupPath  = $BackupPath
  Force       = $true
}
if ($ComputerName) {
  $parameters.ComputerName = $ComputerName
}
if ($ScopeId) {
  $parameters.ScopeId = $ScopeId
}

$status = 'Skipped'
if ($PSCmdlet.ShouldProcess($server, "Import $scopeLabel from $InputPath, backup to $BackupPath")) {
  Import-DhcpServer @parameters
  $status = 'Completed'
  Write-Log -Message "Import completed for $server ($scopeLabel)." -Color Green
}
if ($PassThru -or $DryRun) {
  New-OperationResult -Target $server -Source 'DHCP' -Action 'Import' -Status $status -Detail $InputPath
}
