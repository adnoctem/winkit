#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Check domain controller health over WinRM.
.DESCRIPTION
  Checks services, domain and forest levels, FSMO owners, replication failures,
  local SYSVOL and NETLOGON shares, time, dcdiag and the last 24 hours of errors.
  Replication uses the local DC's inbound metadata and failure records. Run
  dcdiag /test:Replications locally for its additional cross-server checks.
  DNS diagnostics check local registration. Unrecognized diagnostic output and
  unavailable event logs produce warnings. Failed checks return exit code 1.
.PARAMETER Server
  DNS name or IP address of the domain controller.
.PARAMETER Credential
  Domain credential with directory read, remote management and diagnostic access.
.PARAMETER OutputPath
  Append one compact JSON record to this file.
.PARAMETER OperationTimeoutMinutes
  WinRM operation timeout in minutes.
.PARAMETER DryRun
  Run read-only checks and skip file writes and optional external tools.
.PARAMETER PassThru
  Return the report as an object instead of a JSON string.
.EXAMPLE
  .\Test-ADController.ps1 -Server 'dc01.corp.example.com' -Credential (Get-Credential) -OutputPath 'D:\Audit\dc.jsonl'
  Check a domain controller and append the JSON report.
.LINK
  https://github.com/adnoctem/winkit
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core supported. Use an account with remote management rights.
  SYSTEM requires an explicit domain credential and access to any output directory.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
  [Parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string]
  $Server,

  [Parameter(Mandatory = $true)]
  [pscredential]
  $Credential,

  [string]
  $OutputPath,

  [ValidateRange(1, 35791)]
  [int]
  $OperationTimeoutMinutes = 15,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force
. (Join-Path $PSScriptRoot '../lib/ServerHealth.ps1')

function Get-DirectoryFinding {
  param(
    $Directory,

    [string]
    $Fqdn
  )

  if ($Directory.Problem) {
    Get-HealthFinding Directory ADQuery Fail $Directory.Problem
    return
  }

  if (-not $Directory.Domain -or -not $Directory.Forest -or $Directory.Controllers -lt 1 -or $Directory.Domains -lt 1) {
    Get-HealthFinding Directory ADQuery Fail 'Incomplete forest, domain or controller inventory.'
    return
  }

  Get-HealthFinding Directory Domain Pass "$($Directory.Domain) ($($Directory.DomainMode))"
  Get-HealthFinding Directory Forest Pass "$($Directory.Forest) ($($Directory.ForestMode))"
  Get-HealthFinding Directory ReplicaCount Pass "$($Directory.Controllers) controllers in the domain, $($Directory.Domains) domains in the forest."

  # A single DC in a child domain need not own either forest-wide role.
  foreach ($name in 'SchemaMaster', 'DomainNamingMaster', 'PDCEmulator', 'RIDMaster', 'InfrastructureMaster') {
    $owner = $Directory.$name
    $forestRole = $name -in 'SchemaMaster', 'DomainNamingMaster'
    $mustBeLocal = $Directory.Controllers -eq 1 -and (-not $forestRole -or $Directory.Domains -eq 1)
    if ([string]::IsNullOrWhiteSpace($owner)) {
      Get-HealthFinding FSMO $name Fail 'No owner reported.'
    }
    elseif ($mustBeLocal -and $owner -ne $Fqdn) {
      Get-HealthFinding FSMO $name Fail "Owner $owner differs from the only eligible controller $Fqdn."
    }
    else {
      Get-HealthFinding FSMO $name Pass $owner
    }
  }

  if ($Directory.Failures) {
    Get-HealthFinding Replication Failures Fail ($Directory.Failures -join ', ')
  }
  elseif (-not $Directory.ReplicationError) {
    Get-HealthFinding Replication Failures Pass 'No current replication failures reported.'
  }

  if ($Directory.RecoveredLinks) {
    Get-HealthFinding Replication History Warn ($Directory.RecoveredLinks -join ', ')
  }

  if ($Directory.ReplicationError) {
    Get-HealthFinding Replication Query Fail $Directory.ReplicationError
  }
  elseif ($Directory.ExpectsInbound) {
    if (-not $Directory.Inbound -or $Directory.Inbound.Partition -notcontains $Directory.DomainPartition) {
      Get-HealthFinding Replication Inbound Fail 'No inbound domain replication partner. Check topology convergence.'
    }
    foreach ($link in $Directory.Inbound) {
      if (-not $link.LastReplicationSuccess -or $null -eq $link.LastReplicationResult -or
        $link.LastReplicationResult -ne 0 -or $link.ConsecutiveReplicationFailures -gt 0) {
        Get-HealthFinding Replication Inbound Fail "$($link.Partition) partner $($link.Partner), last result $($link.LastReplicationResult), consecutive failures $($link.ConsecutiveReplicationFailures)."
      }
      else {
        Get-HealthFinding Replication Inbound Pass "$($link.Partition) partner $($link.Partner), last success $($link.LastReplicationSuccess)."
      }
    }
  }
}

function Get-DcdiagFinding {
  param(
    $Run,

    [string[]]
    $Tests
  )

  if ($Run.Problem -or $null -eq $Run.ExitCode -or -not $Run.Lines) {
    Get-HealthFinding dcdiag TestSuite Fail "No usable dcdiag result. $($Run.Problem)"
    return
  }

  $lines = @($Run.Lines)
  $failed = @($lines -match '\bfailed test\b')
  if ($Run.ExitCode -ne 0 -or $failed.Count) {
    $detail = $failed
    if (-not $failed.Count) {
      $detail = $Run.Lines | Select-Object -Last 4
    }
    Get-HealthFinding dcdiag TestSuite Fail "dcdiag exit code $($Run.ExitCode). $($detail -join ' ')"
    return
  }

  $missing = foreach ($test in $Tests) {
    if (-not ($lines -match "\bpassed test $test\b")) {
      $test
    }
  }
  if ($missing) {
    Get-HealthFinding dcdiag TestSuite Warn "Could not confirm these tests in the dcdiag output. $($missing -join ', ')"
  }
  else {
    Get-HealthFinding dcdiag TestSuite Pass "Passed $($Tests -join ', ')."
  }
}

$probe = {
  param(
    $Session,

    $Inventory
  )

  if ($Inventory.DomainRole -notin 4, 5) {
    Get-HealthFinding Directory DomainRole Fail 'The target is not a domain controller.'
    return
  }

  $tests = @(
    'Connectivity'
    'Advertising'
    'Services'
    'SysVolCheck'
    'KccEvent'
    'NetLogons'
    'DNS'
  )
  $readDirectory = {
    param(
      [string[]]
      $Tests
    )

    $data = @{}
    try {
      $domain = Get-ADDomain -Server localhost -ErrorAction Stop
      $forest = Get-ADForest -Server localhost -ErrorAction Stop
      $data.Domain = $domain.DNSRoot
      $data.DomainMode = [string]$domain.DomainMode
      $data.Forest = $forest.Name
      $data.ForestMode = [string]$forest.ForestMode
      $data.Domains = @($forest.Domains).Count
      $controllers = @(Get-ADDomainController -Filter * -Server localhost -ErrorAction Stop)
      $data.Controllers = $controllers.Count
      $data.ExpectsInbound = @($controllers | Where-Object {
          $_.Name -ne $env:COMPUTERNAME -and -not $_.IsReadOnly
        }).Count -gt 0
      $data.SchemaMaster = $forest.SchemaMaster
      $data.DomainNamingMaster = $forest.DomainNamingMaster
      $data.PDCEmulator = $domain.PDCEmulator
      $data.RIDMaster = $domain.RIDMaster
      $data.InfrastructureMaster = $domain.InfrastructureMaster
    }
    catch {
      $data.Problem = $_.Exception.Message
    }

    try {
      # dcdiag's Replications test can require a second network hop under WinRM.
      # Query local state without delegating the caller's credentials to a peer.
      $records = @(Get-ADReplicationFailure -Target $env:COMPUTERNAME -Scope Server -ErrorAction Stop)
      $data.Failures = @($records | Where-Object { $_.FailureCount -ne 0 } |
          ForEach-Object { "$($_.Partner) (error $($_.LastError))" })
      $data.RecoveredLinks = @($records | Where-Object { $_.FailureCount -eq 0 } |
          ForEach-Object { "$($_.Partner) (previous error $($_.LastError), failure count now zero)" })
      if ($data.ExpectsInbound) {
        $data.DomainPartition = $domain.DistinguishedName
        $data.Inbound = @(Get-ADReplicationPartnerMetadata -Target $env:COMPUTERNAME -PartnerType Inbound `
            -Partition * -ErrorAction Stop |
            Select-Object Partition, Partner, LastReplicationSuccess, LastReplicationResult, ConsecutiveReplicationFailures)
      }
    }
    catch {
      $data.ReplicationError = $_.Exception.Message
    }

    $shares = foreach ($name in 'SYSVOL', 'NETLOGON') {
      $problem = $null
      try {
        Import-Module -Name SmbShare -ErrorAction Stop
        $share = Get-SmbShare -Name $name -ErrorAction Stop
        if (-not (Test-Path -LiteralPath $share.Path -PathType Container -ErrorAction Stop)) {
          throw 'Share directory unavailable.'
        }
      }
      catch {
        $problem = $_.Exception.Message
      }
      [pscustomobject]@{
        Name    = $name
        Problem = $problem
      }
    }

    $run = @{}
    try {
      $arguments = @($Tests | ForEach-Object { "/test:$_" })
      $arguments += '/DnsRecordRegistration'
      $run.Lines = @(& dcdiag.exe @arguments 2>&1 | ForEach-Object { "$_".Trim() } | Where-Object { $_ })
      $run.ExitCode = $LASTEXITCODE
    }
    catch {
      $run.Problem = $_.Exception.Message
    }

    [pscustomobject]@{
      Directory = [pscustomobject]$data
      Shares    = @($shares)
      Dcdiag    = [pscustomobject]$run
    }
  }

  $state = Invoke-Command -Session $Session -ScriptBlock $readDirectory -ArgumentList (, $tests) -ErrorAction Stop
  Get-DirectoryFinding -Directory $state.Directory -Fqdn $Inventory.Fqdn
  foreach ($share in $state.Shares) {
    if ($share.Problem) {
      Get-HealthFinding Share $share.Name Fail $share.Problem
    }
    else {
      Get-HealthFinding Share $share.Name Pass 'Shared with a local directory.'
    }
  }
  Get-DcdiagFinding -Run $state.Dcdiag -Tests $tests
}

if ($DryRun) {
  $WhatIfPreference = $true
}

$result = Invoke-ServerHealthCheck -Server $Server -Credential $Credential -OperationTimeoutMinutes $OperationTimeoutMinutes -Role AD -Probe $probe

Write-ServerHealthReport -Result $result -OutputPath $OutputPath -PassThru:$PassThru
if (-not $result.success) {
  exit 1
}
exit 0
