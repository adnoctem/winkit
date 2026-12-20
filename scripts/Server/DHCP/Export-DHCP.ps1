#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules DhcpServer
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.4' }

<#
.SYNOPSIS
  Exports DHCP configuration to an XML file.
.DESCRIPTION
  Includes all scopes by default. Supply ScopeId to select individual IPv4 scopes.
.PARAMETER OutputPath
  Destination XML file on the computer running this script.
.PARAMETER ScopeId
  Optional IPv4 scope IDs. The alias Scope is also accepted.
.PARAMETER ComputerName
  Target DHCP server. Defaults to the local computer.
.PARAMETER Leases
  Include DHCP lease data.
.PARAMETER Force
  Allow replacement of an existing output file.
.PARAMETER DryRun
  Preview the operation.
.PARAMETER PassThru
  Return an operation result.
.EXAMPLE
  .\Export-DHCP.ps1 -OutputPath C:\Exports\dhcp.xml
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
  $OutputPath,

  [Parameter(Position = 1)]
  [Alias('Scope')]
  [ipaddress[]]
  $ScopeId,

  [Parameter(Position = 2)]
  [string]
  $ComputerName,

  [switch]
  $Force,

  [switch]
  $Leases,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force

if ($DryRun) {
  $WhatIfPreference = $true
}
if (Test-Path -LiteralPath $OutputPath -PathType Container) {
  throw "OutputPath must name an XML file: $OutputPath"
}
if (-not $Force -and (Test-Path -LiteralPath $OutputPath)) {
  throw "File already exists. Supply -Force to replace it: $OutputPath"
}

$server = if ($ComputerName) { $ComputerName } else { $env:COMPUTERNAME }
$scopeLabel = if ($ScopeId) { $ScopeId -join ', ' } else { 'all scopes' }
$parameters = @{
  File        = $OutputPath
  Leases      = $Leases
  ErrorAction = 'Stop'
  Force       = $Force
}
if ($ComputerName) {
  $parameters.ComputerName = $ComputerName
}
if ($ScopeId) {
  $parameters.ScopeId = $ScopeId
}

$status = 'Skipped'
if ($PSCmdlet.ShouldProcess($OutputPath, "Export $scopeLabel from $server")) {
  Export-DhcpServer @parameters
  $status = 'Completed'
  Write-Log -Message "Export completed for $server ($scopeLabel)." -Color Green
}
if ($PassThru -or $DryRun) {
  New-OperationResult -Target $server -Source 'DHCP' -Action 'Export' -Status $status -Detail $OutputPath
}
