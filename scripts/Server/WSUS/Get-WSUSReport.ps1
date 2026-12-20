#Requires -Version 5.1
#Requires -Module UpdateServices
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Reports updates from a WSUS server.

.DESCRIPTION
  Queries a WSUS server (Get-WsusServer) for updates matching the given
  classification and status - by default critical updates that failed or are
  needed, the patch-compliance signal commonly used for audit purposes - and
  emits a structured report. No HTML templating: output is structured objects
  with optional CSV export via -OutputPath, per winkit conventions.

  Requires the WSUS management module (UpdateServices), which ships with the
  WSUS console feature.

.PARAMETER ServerName
  WSUS server to query. Defaults to the local machine.

.PARAMETER PortNumber
  WSUS port. Defaults to 8530.

.PARAMETER UseSsl
  Connect over HTTPS.

.PARAMETER Classification
  Update classification filter. Defaults to Critical.

.PARAMETER Status
  Update status filter. Defaults to FailedOrNeeded. The Status column records
  this filter. The computer counts show the observed results for each update.

.PARAMETER OutputPath
  Optional CSV file to write the report to.

.PARAMETER DryRun
  Run the query without writing a report file.

.PARAMETER PassThru
  Return report rows without progress messages.

.EXAMPLE
  PS> ./Get-WSUSReport.ps1
  Reports critical updates that failed or are needed on the local WSUS server.

.EXAMPLE
  PS> ./Get-WSUSReport.ps1 -ServerName wsus01.company.com -OutputPath wsus-critical.csv

.LINK
  https://github.com/adnoctem/winkit

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core: Requires the UpdateServices module.
  SYSTEM account: Requires WSUS read access.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $false)]
  [string]
  $ServerName = 'localhost',

  [Parameter(Mandatory = $false)]
  [ValidateRange(1, 65535)]
  [int]
  $PortNumber = 8530,

  [Parameter(Mandatory = $false)]
  [switch]
  $UseSsl,

  [Parameter(Mandatory = $false)]
  [ValidateSet('All', 'Critical', 'Security', 'WSUS')]
  [string]
  $Classification = 'Critical',

  [Parameter(Mandatory = $false)]
  [ValidateSet(
    'NoStatus',
    'InstalledOrNotApplicable',
    'InstalledOrNotApplicableOrNoStatus',
    'Failed',
    'Needed',
    'FailedOrNeeded',
    'Any'
  )]
  [string]
  $Status = 'FailedOrNeeded',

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
  $WhatIfPreference = $true
}

if (-not $PassThru) {
  Write-Log -Message "Querying WSUS server $ServerName for $Classification updates with status $Status..." -Color Cyan
}

try {
  $wsusParams = @{
    Name       = $ServerName
    PortNumber = $PortNumber
  }
  if ($UseSsl) {
    $wsusParams.UseSsl = $true
  }
  $wsusServer = Get-WsusServer @wsusParams -ErrorAction Stop
}
catch {
  Write-Log -Message "Could not connect to the WSUS server: $($_.Exception.Message)" -Color Red
  exit 1
}

try {
  $updates = @(Get-WsusUpdate -UpdateServer $wsusServer -Classification $Classification -Status $Status -ErrorAction Stop)
}
catch {
  Write-Log -Message "WSUS update query failed: $($_.Exception.Message)" -Color Red
  exit 1
}

$report = foreach ($update in $updates) {
  [pscustomobject]@{
    Title                             = $update.Update.Title
    Classification                    = $update.Classification
    Status                            = $Status
    KnowledgeBaseArticle              = $update.Update.KnowledgebaseArticles -join ', '
    ReleaseDate                       = $update.Update.CreationDate
    ComputersWithErrors               = $update.ComputersWithErrors
    ComputersNeedingThisUpdate        = $update.ComputersNeedingThisUpdate
    ComputersWithNoStatus             = $update.ComputersWithNoStatus
    ComputersInstalledOrNotApplicable = $update.ComputersInstalledOrNotApplicable
  }
}

$report = @($report | Sort-Object Title)

if ($report.Count -eq 0) {
  if (-not $PassThru) {
    Write-Log -Message "No $Classification updates with status $Status found." -Color Green
  }
  exit 0
}

$report | Write-Output

if ($OutputPath -and $PSCmdlet.ShouldProcess($OutputPath, 'Write report')) {
  $report | Export-Csv -LiteralPath $OutputPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
  if (-not $PassThru) {
    Write-Log -Message "Report written to $OutputPath" -Color Gray
  }
}

if (-not $PassThru) {
  Write-Log -Message "$($report.Count) update(s) found." -Color Yellow
}
exit 0
