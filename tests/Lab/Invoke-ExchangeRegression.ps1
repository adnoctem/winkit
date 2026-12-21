#Requires -Version 5.1

<#
.SYNOPSIS
  Check one Exchange SE CU1 deployment step inside the disposable Mailbox guest.
.DESCRIPTION
  Run locally as the elevated lab operator. Keep Windows restarts and the return
  to an interactive domain sign-in under operator control. Prepare changes the
  forest schema. Prepare and Install invoke Setup with diagnostics off.
.PARAMETER Step
  Which deployment step to check. Prerequisites stages the temporary service timeout.
.PARAMETER Apply
  Allow execution after confirmation. The default prints the plan.
.PARAMETER AcceptLabTerms
  Explicitly authorize the Exchange terms for Prepare or Install in this lab.
.EXAMPLE
  .\tests\Lab\Invoke-ExchangeRegression.ps1 -Step Validate -Apply
.NOTES
  Author: MVProwess
  License: MIT
  Requires Desktop Experience. Run interactively, never as SYSTEM.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param (
  [Parameter(Mandatory = $true)]
  [ValidateSet('Validate', 'Prerequisites', 'Prepare', 'Install', 'Verify')]
  [string]
  $Step,

  [switch]
  $Apply,

  [switch]
  $AcceptLabTerms
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Lab.ps1')
$config = Import-PowerShellDataFile -LiteralPath "$PSScriptRoot\lab.deployment.psd1"
$target = $config.Exchange
$server = "$($target.Name).$($config.Domain)"
$operation = "Exchange SE CU1 $Step"
if ($Step -eq 'Prepare') {
  $operation += ' including forest schema extension'
}
if (-not $Apply) {
  Write-Output "$operation on $server"
  return
}
if (-not $PSCmdlet.ShouldProcess($server, $operation)) {
  return
}
if ($Step -in 'Prepare', 'Install' -and -not $AcceptLabTerms) {
  throw 'Setup requires explicit -AcceptLabTerms.'
}

$machine = Get-CimInstance Win32_ComputerSystem
$adapter = @(Get-NetAdapter -Physical | Where-Object Status -EQ 'Up')
$operator = [Security.Principal.WindowsIdentity]::GetCurrent()
$principal = [Security.Principal.WindowsPrincipal]::new($operator)
if ($config.Disposable -isnot [bool] -or -not $config.Disposable -or
  $config.Domain -notmatch '^[a-z0-9-]+(\.[a-z0-9-]+)*\.(internal|test)$' -or
  $machine.Manufacturer -notlike 'VMware*' -or $machine.Name -ne $target.Name -or
  $machine.Domain -ne $config.Domain -or $machine.DomainRole -ne 3 -or
  $adapter.Count -ne 1 -or $adapter[0].MacAddress -ne $target.Mac -or
  $PSSenderInfo -or $operator.Name -ne $config.User -or
  -not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
  throw 'Expected an elevated local domain sign-in on the disposable VMware member server.'
}
$resolved = @((Resolve-DnsName $server -Type A).IPAddress)
$local = @(Get-NetIPAddress -InterfaceIndex $adapter[0].ifIndex -AddressFamily IPv4)
if ($resolved.Count -ne 1 -or $resolved[0] -ne $target.Ip -or $target.Ip -notin $local.IPAddress) {
  throw 'Lab DNS and the local address must match the configured guest.'
}

$media = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=5' |
    ForEach-Object { Join-Path ($_.DeviceID + '\') 'Setup.exe' } |
    Where-Object { Test-Path -LiteralPath $_ -PathType Leaf })
if ($media.Count -ne 1) {
  throw 'Mount exactly one Exchange SE CU1 setup DVD.'
}
$version = (Get-Item -LiteralPath $media[0]).VersionInfo
if ($version.FileMajorPart -ne 15 -or $version.FileMinorPart -ne 2 -or $version.FileBuildPart -ne 2956 -or $version.FilePrivatePart -ne 4) {
  throw 'Unexpected Setup file version for SE CU1.'
}

$repo = (Get-Item "$PSScriptRoot\..\..").FullName
$output = "$repo\build\lab\$([guid]::NewGuid().ToString('N'))"
$null = New-Item -Path $output -ItemType Directory
$options = @{
  DomainName              = $config.Domain
  OrganizationName        = $config.Organization
  ExchangeVersion         = 'SE-CU1'
  ExchangeMediaPath       = $media[0]
  OperationTimeoutMinutes = 60
  SetupTimeoutMinutes     = 120
  OutputPath              = "$output\$Step.jsonl"
  Confirm                 = $false
}
$expected = $Step
if ($Step -eq 'Prepare') {
  $options.LocalPrepare = $true
  $options.ConfirmSchemaExtension = $true
}
elseif ($Step -eq 'Install') {
  $options.LocalInstall = $true
}
else {
  $options.Mode = 'Full'
  $options.Server = $server
  $options.Credential = Get-Credential -UserName $config.User -Message 'Lab domain operator'
  if ($Step -eq 'Prerequisites') {
    $expected = 'Install'
    $options.PrerequisitesOnly = $true
    $options.ExtendServiceTimeout = $true
  }
  $options.Phase = $expected
}

Write-Output "Deployment reports in $output"
$rows = @(& "$repo\scripts\Server\Exchange\Initialize-ExchangeServer.ps1" @options)
$code = $LASTEXITCODE
if ($rows.rebootRequired -contains $true) {
  Write-Warning 'Restart the guest before continuing. Inspect the phase report first.'
}
Assert-LabPhase -Results $rows -Expected $expected -ExitCode $code
Write-Output "$Step passed. Reports in $output"
