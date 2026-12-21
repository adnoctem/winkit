#Requires -Version 5.1

<#
.SYNOPSIS
  Exercise a one-shot replica build or migration on a disposable two-server topology.
.DESCRIPTION
  Run on the Workstation host. Supply a separate inventory with exactly one controller
  followed by a fresh workgroup server. Both guests must already be running.
  The migration variant transfers all roles and demotes the original controller.
.PARAMETER Migration
  Enable the destructive FSMO transfer and demotion phases.
.PARAMETER Apply
  Allow changes after confirmation. The default prints the plan.
.EXAMPLE
  .\tests\Lab\Invoke-ReplicaRegression.ps1 -Migration -WhatIf
.NOTES
  Author: MVProwess
  License: MIT
  Requires an interactive Windows Workstation host. No SYSTEM or Server Core support.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param (
  [switch]
  $Migration,

  [switch]
  $Apply
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Lab.ps1')
$config = Import-PowerShellDataFile -LiteralPath "$PSScriptRoot\lab.deployment.psd1"
$nodes = @(Get-LabTarget $config)
if ($nodes.Count -ne 2 -or $config.Disposable -ne $true -or $config.Disposable -isnot [bool]) {
  throw 'Expected a disposable deployment inventory with two servers.'
}

$old = $nodes[0]
$new = $nodes[1]
$phases = @('validate', 'join', 'promote', 'verify')
if ($Migration) {
  $phases += 'fsmo', 'demote'
}
$operation = "Run $($phases -join ', ') from $($old.Name) to $($new.Name)"
if (-not $Apply) {
  Write-Output $operation
  return
}
if (-not $PSCmdlet.ShouldProcess($config.Domain, $operation)) {
  return
}

$running = @(Invoke-LabVmrun -Arguments list)
foreach ($node in $nodes) {
  if ($node.Path -notin $running) {
    throw "Start the disposable guest $($node.Name) first."
  }
}
$domain = Get-Credential -UserName $config.User -Message 'Disposable domain admin'
$local = Get-Credential -UserName "$($new.Name)\Administrator" -Message 'New server local admin'
$primary = Connect-LabGuest $old $config.Domain $domain
try {
  $single = Invoke-Command -Session $primary -ScriptBlock {
    $forest = Get-ADForest -Server localhost
    $controllers = @(Get-ADDomainController -Filter * -Server localhost)
    $system = Get-CimInstance Win32_ComputerSystem
    return ($system.Manufacturer -like 'VMware*' -and $forest.Name -eq $using:config.Domain -and $forest.Domains.Count -eq 1 -and
      $controllers.Count -eq 1 -and $controllers[0].Name -eq $using:old.Name)
  }
  if (-not $single) {
    throw 'Expected a single-controller VMware forest.'
  }
  $candidate = Connect-LabGuest $new $config.Domain $local -Workgroup
  try {
    $dns = Invoke-Command -Session $candidate -ScriptBlock {
      (Get-DnsClientServerAddress -AddressFamily IPv4).ServerAddresses
    }
    if ($old.IP -notin $dns) {
      throw 'The candidate must use the existing controller for DNS.'
    }
  }
  finally {
    Remove-PSSession -Session $candidate
  }
}
finally {
  Remove-PSSession -Session $primary
}

$repo = (Get-Item "$PSScriptRoot\..\..").FullName
$output = "$repo\build\lab\$([guid]::NewGuid().ToString('N'))"
$null = New-Item -Path $output -ItemType Directory
$options = @{
  Server                        = $new.IP
  DomainName                    = $config.Domain
  Credential                    = $domain
  LocalCredential               = $local
  SafeModeAdministratorPassword = Read-Host 'New DSRM password' -AsSecureString
  ExistingDomainController      = $old.IP
  OutputPath                    = "$output\replica.jsonl"
  Confirm                       = $false
  PassThru                      = $true
}
if ($Migration) {
  $options.TransferFsmoRoles = $true
  $options.DemoteOldController = $old.IP
  $options.ConfirmDemotion = $true
  $options.DemotedAdministratorPassword = Read-Host 'Local administrator password for the demoted server' -AsSecureString
}

Write-Output "Deployment reports in $output"
$rows = @(& "$repo\scripts\Server\ADDS\Add-ADController.ps1" @options)
$code = $LASTEXITCODE
Assert-LabPhase -Results $rows -Expected $phases -ExitCode $code
$session = Connect-LabGuest $new $config.Domain $domain
try {
  $state = Invoke-Command -Session $session -ScriptBlock {
    $domainState = Get-ADDomain -Server localhost
    $forest = Get-ADForest -Server localhost
    [pscustomobject]@{
      Controllers = @(Get-ADDomainController -Filter * -Server localhost).Name
      Owners      = @($domainState.PDCEmulator, $domainState.InfrastructureMaster, $domainState.RIDMaster, $forest.SchemaMaster, $forest.DomainNamingMaster)
    }
  }
  $state | ConvertTo-Json | Set-Content -LiteralPath "$output\topology.json" -Encoding UTF8
  $expected = if ($Migration) { $new.Name } else { $nodes.Name }
  if ((Compare-Object @($expected) @($state.Controllers)) -or
    ($Migration -and @($state.Owners -ne "$($new.Name).$($config.Domain)").Count)) {
    throw 'Unexpected controller list or FSMO owners after deployment.'
  }
}
finally {
  Remove-PSSession -Session $session
}
$health = & "$repo\scripts\Server\ADDS\Test-ADController.ps1" -Server $new.IP -Credential $domain -OutputPath "$output\health.jsonl" -PassThru
if ($LASTEXITCODE -or $health.success -ne $true) {
  throw 'New controller failed its health check.'
}
Write-Output "Controller validation passed. Reports in $output"
