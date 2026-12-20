#Requires -Version 5.1
#Requires -Module ActiveDirectory
#Requires -Module GroupPolicy
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Checks GPO replication health across all domain controllers.

.DESCRIPTION
  For every domain controller, compares each GPO's DSVersion (the version
  stored in Active Directory) against SysVolVersion (the version stored on
  the DC's SYSVOL share). A mismatch between the two on any DC is the
  standard diagnostic signal for GPO replication problems. Both user and
  computer versions must match across controllers. A missing version, policy
  or controller response prevents a successful result.

  Read-only diagnostic - nothing is modified, making it safe to run against
  any DC, including one you prefer not to touch otherwise.

  Emits structured report objects to the success stream; -OutputPath writes
  them as CSV (Export-AD.ps1 convention). No elevation needed. Requires the
  GroupPolicy and ActiveDirectory modules (RSAT).

.PARAMETER Server
  Optional domain controller to target for the DC enumeration.

.PARAMETER OutputPath
  Optional CSV file to write the report to.

.PARAMETER DryRun
  Collect the report without writing a CSV.

.PARAMETER PassThru
  Return report rows without progress messages.

.EXAMPLE
  PS> ./Get-ADGPOReplication.ps1
  Reports DSVersion vs SysVolVersion for every GPO on every DC.

.EXAMPLE
  PS> ./Get-ADGPOReplication.ps1 -OutputPath gpo-replication.csv

.LINK
  https://github.com/adnoctem/winkit

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core: Requires the GroupPolicy and ActiveDirectory modules.
  SYSTEM account: Requires directory and SYSVOL access.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $false)]
  [string]
  $Server,

  [Parameter(Mandatory = $false)]
  [string]
  $OutputPath,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force

if ($DryRun) {
  Import-Module -Name GroupPolicy -ErrorAction Stop
  $WhatIfPreference = $true
}

$commonParams = @{}
if ($Server) {
  $commonParams.Server = $Server
}

if (-not $PassThru) {
  Write-Log -Message 'Enumerating domain controllers...' -Color Cyan
}
try {
  $domainControllers = @(Get-ADDomainController -Filter * @commonParams -ErrorAction Stop)
}
catch {
  Write-Log -Message "Domain controller query failed: $($_.Exception.Message)" -Color Red
  exit 1
}

if ($domainControllers.Count -eq 0) {
  Write-Log -Message 'No domain controllers found.' -Color Red
  exit 1
}

$report = @()
$failedDcs = 0


foreach ($dc in $domainControllers) {
  if (-not $PassThru) {
    Write-Log -Message "Checking GPO replication on $($dc.Name)..." -Color Cyan
  }

  $gpos = @()
  try {
    $gpos = @(Get-GPO -All -Server $dc.HostName -ErrorAction Stop)
  }
  catch {
    $failedDcs++
    Write-Log -Message "  Could not query GPOs on $($dc.Name): $($_.Exception.Message)" -Color Red
    continue
  }

  foreach ($gpo in $gpos) {
    # A GPO stores user and machine versions separately. Zero is a valid version.
    $dsVersion = $null
    $sysVolVersion = $null
    if ($null -ne $gpo.User.DSVersion -and $null -ne $gpo.Computer.DSVersion) {
      $dsVersion = ([long]$gpo.User.DSVersion -shl 16) -bor [long]$gpo.Computer.DSVersion
    }
    if ($null -ne $gpo.User.SysvolVersion -and $null -ne $gpo.Computer.SysvolVersion) {
      $sysVolVersion = ([long]$gpo.User.SysvolVersion -shl 16) -bor [long]$gpo.Computer.SysvolVersion
    }
    $report += [pscustomobject]@{
      DomainController = $dc.Name
      GpoName          = $gpo.DisplayName
      GpoId            = $gpo.Id
      DSVersion        = $dsVersion
      SysVolVersion    = $sysVolVersion
      InSync           = $false
    }
  }
}

foreach ($policy in ($report | Group-Object -Property GpoId)) {
  $controllers = @($policy.Group.DomainController | Sort-Object -Unique)
  if ($controllers.Count -ne $domainControllers.Count -or $policy.Count -ne $domainControllers.Count) {
    continue
  }

  $expected = $policy.Group[0].DSVersion
  $different = @($policy.Group | Where-Object { $_.DSVersion -ne $expected -or $_.SysVolVersion -ne $expected })
  if ($null -ne $expected -and $different.Count -eq 0) {
    foreach ($row in $policy.Group) {
      $row.InSync = $true
    }
  }
}

$report = @($report | Sort-Object GpoName, DomainController)

if ($report.Count -eq 0) {
  Write-Log -Message 'No GPOs found (or none could be queried).' -Color Yellow
  exit 1
}

$report | Write-Output

if ($OutputPath -and $PSCmdlet.ShouldProcess($OutputPath, 'Write GPO replication report')) {
  $report | Export-Csv -LiteralPath $OutputPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
  Write-Log -Message "Report written to $OutputPath" -Color Gray
}

$outOfSync = @($report | Where-Object { -not $_.InSync }).Count
if ($outOfSync -gt 0 -or $failedDcs -gt 0) {
  Write-Log -Message "$outOfSync GPO/DC combination(s) out of sync - investigate GPO replication." -Color Red
  exit 1
}

if (-not $PassThru) {
  Write-Log -Message "All $($report.Count) GPO/DC combinations in sync." -Color Green
}
exit 0
