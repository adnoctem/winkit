#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.4' }

<#
.SYNOPSIS
  Check an Exchange Mailbox server or Management Tools computer.
.DESCRIPTION
  Reads service, disk, time and recent event data through WinRM. Full mode
  checks the Mailbox role and database mount state through the target's
  Exchange PowerShell endpoint using its DNS name and Kerberos. Run from
  a domain computer with working DNS and the required Exchange permissions.
  ManagementTools mode checks the registered snap-in without requiring a
  Mailbox role. Failed checks return exit code 1.
.PARAMETER Server
  DNS name or IP address for the initial WinRM connection.
.PARAMETER Credential
  Domain account with remote management rights and permission to read
  Exchange server and database state.
.PARAMETER Mode
  Full for a Mailbox server (default) or ManagementTools for a tools computer.
.PARAMETER IncludeHealthChecker
  Download Microsoft's signed CSS Exchange Health Checker, verify and stage it
  on the Mailbox server and report the resulting file paths. Requires local
  administrator and Organization Management rights. Explicit CVE findings
  in the text report produce a warning. Review the full reports separately.
.PARAMETER LocalHealthCheckerPath
  Run only the signed Microsoft HealthChecker.ps1 from an elevated local domain
  sign-in on the Mailbox server. Use this when a WinRM session cannot open
  Exchange PowerShell. No download or credential delegation is needed.
.PARAMETER HealthCheckerTimeoutMinutes
  Maximum wait for the optional Health Checker. A timeout leaves the report
  directory on the target and reports a warning.
.PARAMETER OutputPath
  Append one compact JSON record to this file.
.PARAMETER OperationTimeoutMinutes
  WinRM operation timeout in minutes.
.PARAMETER DryRun
  Run read-only checks and skip file writes and optional external tools.
.PARAMETER PassThru
  Return the report as an object instead of a JSON string.
.EXAMPLE
  .\Test-ExchangeServer.ps1 -Server ex01.corp.example.com -Credential (Get-Credential) -PassThru
  Return an object with Mailbox server diagnostics.
.EXAMPLE
  .\Test-ExchangeServer.ps1 -Server tools01.corp.example.com -Credential (Get-Credential) -Mode ManagementTools
  Test a management station without querying Mailbox services.
.EXAMPLE
  .\Test-ExchangeServer.ps1 -LocalHealthCheckerPath 'D:\Audit\HealthChecker.ps1'
  Run the optional report locally on the Mailbox server.
.LINK
  https://github.com/adnoctem/winkit
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core supported. Use an account with remote management rights.
  SYSTEM requires an explicit domain credential and access to any output directory.
#>

[CmdletBinding(SupportsShouldProcess = $true, DefaultParameterSetName = 'Remote')]
param(
  [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
  [ValidateNotNullOrEmpty()]
  [string]
  $Server,

  [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
  [pscredential]
  $Credential,

  [string]
  $OutputPath,

  [Parameter(ParameterSetName = 'Remote')]
  [ValidateSet('Full', 'ManagementTools')]
  [string]
  $Mode = 'Full',

  [Parameter(ParameterSetName = 'Remote')]
  [switch]
  $IncludeHealthChecker,

  [Parameter(Mandatory = $true, ParameterSetName = 'Local')]
  [ValidateNotNullOrEmpty()]
  [string]
  $LocalHealthCheckerPath,

  [Parameter(ParameterSetName = 'Remote')]

  [ValidateRange(1, 35791)]
  [int]
  $OperationTimeoutMinutes = 45,

  [ValidateRange(1, 35791)]
  [int]
  $HealthCheckerTimeoutMinutes = 30,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force
. (Join-Path $PSScriptRoot '../lib/ServerHealth.ps1')

if ($IncludeHealthChecker -and $Mode -eq 'ManagementTools') {
  throw '-IncludeHealthChecker requires a Mailbox server.'
}

function Get-ExchangeRoleFinding {
  param(
    $Inventory,

    [pscredential]
    $Credential
  )

  $exchangeSession = $null
  $exchangeModule = $null
  $category = 'ManagementShell'
  $target = 'ExchangeEndpoint'
  try {
    if ([uri]::CheckHostName($Inventory.Fqdn) -ne 'Dns' -or
      -not $Inventory.Fqdn.Contains('.') -or ($Inventory.Fqdn -split '\.')[0] -ne $Inventory.Name) {
      throw 'Could not determine the Exchange server DNS name for Kerberos.'
    }

    $connection = @{
      ConfigurationName = 'Microsoft.Exchange'
      ConnectionUri     = [uribuilder]::new('http', $Inventory.Fqdn, 80, '/PowerShell/').Uri
      Authentication    = 'Kerberos'
      Credential        = $Credential
      ErrorAction       = 'Stop'
    }
    $exchangeSession = New-PSSession @connection
    $import = @{
      Session             = $exchangeSession
      CommandName         = @('Get-ExchangeServer', 'Get-MailboxDatabase')
      Prefix              = 'WinkitHealth'
      DisableNameChecking = $true
      ErrorAction         = 'Stop'
    }
    $exchangeModule = Import-PSSession @import
    Get-HealthFinding $category $target Pass "Connected to $($Inventory.Fqdn) with Kerberos."

    $category = 'Server'
    $target = 'Get-ExchangeServer'
    $info = Get-WinkitHealthExchangeServer -Identity $Inventory.Name -ErrorAction Stop
    if ($info.Name -ne $Inventory.Name -or -not $info.AdminDisplayVersion -or [string]$info.ServerRole -notmatch '\bMailbox\b') {
      throw "Expected a Mailbox server named '$($Inventory.Name)'. Check the server identity, role and version."
    }
    Get-HealthFinding $category $info.Name Pass "$($info.AdminDisplayVersion), roles $($info.ServerRole)"

    $category = 'Database'
    $target = 'Get-MailboxDatabase'
    $databases = @(Get-WinkitHealthMailboxDatabase -Server $Inventory.Name -Status -ErrorAction Stop)
    $mounted = @($databases | Where-Object { $_.Mounted -is [bool] -and $_.Mounted })
    $detail = "$($mounted.Count) of $($databases.Count) databases mounted."
    if (-not $databases.Count) {
      Get-HealthFinding Database MailboxDatabases Warn 'No mailbox databases returned.'
    }
    elseif ($mounted.Count -ne $databases.Count) {
      $unconfirmed = $databases | Where-Object { $_.Mounted -isnot [bool] -or -not $_.Mounted }
      Get-HealthFinding Database MailboxDatabases Warn "$detail Mount not confirmed for $($unconfirmed.Name -join ', ')."
    }
    else {
      Get-HealthFinding Database MailboxDatabases Pass $detail
    }
  }
  catch {
    Get-HealthFinding $category $target Fail $_.Exception.Message
  }
  finally {
    if ($exchangeModule) {
      Remove-Module -ModuleInfo $exchangeModule -Force -WhatIf:$false -Confirm:$false -ErrorAction SilentlyContinue
    }
    if ($exchangeSession) {
      Remove-PSSession -Session $exchangeSession -WhatIf:$false -Confirm:$false -ErrorAction SilentlyContinue
    }
  }
}

function Get-ExchangeDiskFinding {
  param(
    $Session
  )

  try {
    $disks = @(Invoke-Command -Session $Session -ErrorAction Stop -ScriptBlock {
        Import-Module -Name CimCmdlets -ErrorAction Stop
        Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction Stop |
          Select-Object DeviceID, Size, FreeSpace
      })
    if (-not $disks.Count) {
      throw 'No fixed disks returned.'
    }

    foreach ($disk in $disks) {
      if ($disk.Size -le 0 -or $null -eq $disk.FreeSpace) {
        Get-HealthFinding Disk $disk.DeviceID Warn 'Disk capacity unavailable.'
        continue
      }
      $percent = 100 * $disk.FreeSpace / $disk.Size
      $status = 'Pass'
      if ($percent -lt 15) {
        $status = 'Warn'
      }
      $detail = '{0:N1} GB free ({1:N1}%)' -f ($disk.FreeSpace / 1GB), $percent
      Get-HealthFinding Disk $disk.DeviceID $status $detail
    }
  }
  catch {
    Get-HealthFinding Disk Inventory Warn $_.Exception.Message
  }
}

function Get-HealthCheckerFinding {
  param(
    $Run,

    [string]
    $Directory,

    [int]
    $TimeoutMinutes,

    [switch]
    $LocalRun
  )

  # The checker uses either the short name or the FQDN in the report filename.
  $hostPattern = [regex]::Escape([string]$Run.ComputerName)
  $pattern = '^HealthChecker-' + $hostPattern + '(?:\.[\w.-]+)?-\d+\.(?:txt|xml|html)$'
  $reports = @($Run.Reports | Where-Object { $_ -and $hostPattern -and [IO.Path]::GetFileName($_) -match $pattern })
  if ($null -eq $Run.Finished) {
    Get-HealthFinding HealthChecker Run Fail "No result returned. Check $Directory."
  }
  elseif (-not $Run.Finished) {
    Get-HealthFinding HealthChecker Run Warn "Completion unconfirmed after $TimeoutMinutes minutes. Check $Directory."
  }
  elseif ($Run.ShellFailed -and $LocalRun) {
    Get-HealthFinding HealthChecker Run Fail "Open Exchange Management Shell locally and check the connection. See $Directory."
  }
  elseif ($Run.ShellFailed) {
    $message = "Health Checker could not open Exchange PowerShell. From an elevated domain sign-in on the Mailbox server, run "
    $quotedDirectory = $Directory.Replace("'", "''")
    $message += "Test-ExchangeServer.ps1 -LocalHealthCheckerPath '$quotedDirectory\HealthChecker.ps1'."
    Get-HealthFinding HealthChecker Run Fail $message
  }
  elseif ($null -eq $Run.ExitCode -or $Run.ExitCode -ne 0 -or -not $reports) {
    Get-HealthFinding HealthChecker Run Fail "No verified report completion. Exit code $($Run.ExitCode). Check $Directory."
  }
  else {
    $detail = "Reports generated. Review $($reports -join ', ')."
    if ($Run.CveCount -gt 0) {
      Get-HealthFinding HealthChecker Run Warn "Microsoft Health Checker flagged $($Run.CveCount) distinct CVEs. $detail"
    }
    else {
      Get-HealthFinding HealthChecker Run Pass $detail
    }
  }
}

function Invoke-ExchangeHealthChecker {
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    $Session,

    [string]
    $ComputerName,

    [int]
    $TimeoutMinutes,

    [string]
    $LocalPath
  )

  if (-not $PSCmdlet.ShouldProcess($ComputerName, 'Stage, verify and run the Microsoft Exchange Health Checker')) {
    Get-HealthFinding HealthChecker Run Skipped 'Health Checker was declined or previewed.'
    return
  }

  $runId = [guid]::NewGuid().ToString('N')
  $localFile = Join-Path $env:TEMP "winkit-HealthChecker-$runId.ps1"
  try {
    if ($LocalPath) {
      if ($PSSenderInfo) {
        throw 'Use an elevated local sign-in on the Exchange server.'
      }
      $localFile = (Get-Item -LiteralPath $LocalPath -ErrorAction Stop).FullName
      if ([IO.Path]::GetFileName($localFile) -ne 'HealthChecker.ps1') {
        throw 'Select the original Microsoft HealthChecker.ps1 file.'
      }
    }
    else {
      $download = @{
        Uri             = 'https://github.com/microsoft/CSS-Exchange/releases/latest/download/HealthChecker.ps1'
        OutFile         = $localFile
        UseBasicParsing = $true
        ErrorAction     = 'Stop'
      }
      Invoke-WebRequest @download
    }
    $digest = (Get-FileHash -LiteralPath $localFile -Algorithm SHA256 -ErrorAction Stop).Hash
    $signature = Get-AuthenticodeSignature -LiteralPath $localFile -ErrorAction Stop
    if ($signature.Status -ne 'Valid' -or
      $signature.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) -ne 'Microsoft Corporation') {
      throw 'HealthChecker.ps1 requires a valid Microsoft Corporation signature.'
    }

    $makeDirectory = {
      param(
        [string]
        $directoryId
      )

      $path = Join-Path $env:LOCALAPPDATA "winkit-healthchecker-$directoryId"
      (New-Item -Path $path -ItemType Directory -ErrorAction Stop).FullName
    }
    if ($LocalPath) {
      $directory = & $makeDirectory $runId
      Copy-Item -LiteralPath $localFile -Destination $directory -ErrorAction Stop
    }
    else {
      $directory = Invoke-Command -Session $Session -ArgumentList $runId -ErrorAction Stop -ScriptBlock $makeDirectory
      $remoteFile = Join-Path $directory 'HealthChecker.ps1'
      Copy-Item -LiteralPath $localFile -Destination $remoteFile -ToSession $Session -ErrorAction Stop
    }

    $runChecker = {
      param(
        [string]
        $Directory,

        [string]
        $Digest,

        [int]
        $Minutes
      )

      $ErrorActionPreference = 'Stop'
      $path = Join-Path $Directory 'HealthChecker.ps1'
      if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $Digest) {
        throw 'Staged Health Checker does not match the verified download.'
      }

      $launch = @{
        FilePath               = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        ArgumentList           = @(
          '-NoProfile'
          '-NonInteractive'
          '-File'
          ('"{0}"' -f $path)
          '-Server'
          $env:COMPUTERNAME
          '-OutputFilePath'
          ('"{0}"' -f $Directory)
          '-SkipVersionCheck'
        )
        WorkingDirectory       = $Directory
        RedirectStandardOutput = Join-Path $Directory 'stdout.log'
        RedirectStandardError  = Join-Path $Directory 'stderr.log'
        WindowStyle            = 'Hidden'
        PassThru               = $true
      }

      $process = Start-Process @launch
      try {
        # Retain the process handle so Windows PowerShell can read the exit code after the process exits.
        $null = $process.Handle
        $finished = $process.WaitForExit($Minutes * 60000)
        $reports = @(Get-ChildItem -LiteralPath $Directory -File -Filter "HealthChecker-*" |
            Where-Object { $_.Extension -in '.txt', '.xml', '.html' -and $_.Length -gt 0 } |
            Select-Object -ExpandProperty FullName)
        $exitCode = $null
        $cveCount = 0
        $shellFailed = $false
        if ($finished) {
          $process.WaitForExit()
          $exitCode = $process.ExitCode
          $textReports = @($reports | Where-Object { $_ -match '-\d+\.txt$' })
          if ($textReports.Count) {
            $pattern = '^\s*Security Vulnerability:\s*(CVE-\d{4}-\d+)'
            $cves = Select-String -LiteralPath $textReports -Pattern $pattern |
              ForEach-Object { $_.Matches[0].Groups[1].Value } |
              Sort-Object -Unique
            $cveCount = @($cves).Count
          }
          $shellFailed = Select-String -LiteralPath $launch.RedirectStandardOutput -Quiet -SimpleMatch 'Failed to load Exchange Shell'
        }
        [pscustomobject]@{
          CveCount     = $cveCount
          ComputerName = $env:COMPUTERNAME
          ShellFailed  = $shellFailed
          Finished     = $finished
          ExitCode     = $exitCode
          Reports      = $reports
        }
      }
      finally {
        $process.Dispose()
      }
    }

    if ($LocalPath) {
      $run = & $runChecker $directory $digest $TimeoutMinutes
    }
    else {
      $run = Invoke-Command -Session $Session -ScriptBlock $runChecker -ArgumentList $directory, $digest, $TimeoutMinutes -ErrorAction Stop
    }
    Get-HealthCheckerFinding -Run $run -Directory $directory -TimeoutMinutes $TimeoutMinutes -LocalRun:([bool]$LocalPath)
  }
  catch {
    Get-HealthFinding HealthChecker Run Fail $_.Exception.Message
  }
  finally {
    if (-not $LocalPath) {
      Remove-Item -LiteralPath $localFile -Force -Confirm:$false -ErrorAction SilentlyContinue
    }
  }
}

$checkerOptions = @{ TimeoutMinutes = $HealthCheckerTimeoutMinutes }

$probe = {
  param(
    $Session,

    $Inventory
  )

  Get-ExchangeDiskFinding -Session $Session
  if ($Mode -eq 'ManagementTools') {
    try {
      Invoke-Command -Session $Session -ErrorAction Stop -ScriptBlock {
        Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop
      }
      Get-HealthFinding ManagementShell ExchangeSnapin Pass 'Management Tools snap-in loaded.'
    }
    catch {
      Get-HealthFinding ManagementShell ExchangeSnapin Fail $_.Exception.Message
    }
    return
  }

  Get-ExchangeRoleFinding -Inventory $Inventory -Credential $Credential
  if ($IncludeHealthChecker) {
    Invoke-ExchangeHealthChecker -Session $Session -ComputerName $Inventory.Name @checkerOptions
  }
}

if ($DryRun) {
  $WhatIfPreference = $true
}

if ($PSCmdlet.ParameterSetName -eq 'Local') {
  $started = [datetime]::UtcNow
  $check = Invoke-ExchangeHealthChecker -ComputerName $env:COMPUTERNAME -LocalPath $LocalHealthCheckerPath @checkerOptions
  $result = Get-ServerHealthReport -Server $env:COMPUTERNAME -Started $started -Diagnostics @($check)
}
else {
  $result = Invoke-ServerHealthCheck -Server $Server -Credential $Credential -OperationTimeoutMinutes $OperationTimeoutMinutes -Role $Mode -Probe $probe
}

Write-ServerHealthReport -Result $result -OutputPath $OutputPath -PassThru:$PassThru
if (-not $result.success) {
  exit 1
}
exit 0
