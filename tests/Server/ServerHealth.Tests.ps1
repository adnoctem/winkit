#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Server health checks' {
  BeforeAll {
    Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4
    $root = Join-Path $PSScriptRoot '../../scripts/Server'
    . (Join-Path $root 'lib/ServerHealth.ps1')
    $script:adPath = Join-Path $root 'ADDS/Test-ADController.ps1'
    $script:exchangePath = Join-Path $root 'Exchange/Test-ExchangeServer.ps1'
    foreach ($path in $adPath, $exchangePath) {
      $ast = [Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
      foreach ($statement in $ast.EndBlock.Statements) {
        if ($statement -is [Management.Automation.Language.FunctionDefinitionAst]) {
          Set-Item -Path ("Function:" + $statement.Name) -Value $statement.Body.GetScriptBlock()
        }
      }
    }

    $script:credential = [pscredential]::new('CORP\Operator', [securestring]::new())
    function Get-WinkitHealthExchangeServer {
      param(
        [string]
        $Identity
      )
      throw "Unexpected server query for $Identity"
    }

    function Get-WinkitHealthMailboxDatabase {
      param(
        [string]
        $Server,

        [switch]
        $Status
      )
      throw "Unexpected query for $Server (status $Status)"
    }
  }

  BeforeEach {
    $script:inventory = @{
      Name       = 'EX01'
      Fqdn       = 'EX01.corp.example.com'
      TimeSource = 'dc01.corp.example.com'
      Logs       = @(@{
          Name  = 'Application'
          Count = 0
        })
      Services   = @()
    }
    Mock New-PSSession { 'simulated session' }
    Mock Remove-PSSession {} -RemoveParameterType Session
  }

  Context 'On-demand diagnostics' {
    It 'reports one JSON record on a connection failure and mirrors it to disk' {
      Mock New-PSSession { throw 'WinRM unavailable' }
      $path = Join-Path $TestDrive 'dc.jsonl'
      $lines = @(& $adPath -Server dc01 -Credential $credential -OutputPath $path)
      $LASTEXITCODE | Should -Be 1
      $lines.Count | Should -Be 1
      Get-Content $path | Should -BeExactly $lines[0]
      ($lines[0] | ConvertFrom-Json).error | Should -Match 'WinRM unavailable'
      Should -Invoke Remove-PSSession -Times 0
    }

    It 'cleans up the session and prevents writes on a failing dry run' {
      Mock Invoke-Command { throw 'inventory unavailable' } -RemoveParameterType Session
      $path = Join-Path $TestDrive 'ex.jsonl'
      $result = & $exchangePath -Server ex01 -Credential $credential -DryRun -OutputPath $path -PassThru
      $LASTEXITCODE | Should -Be 1
      $result.success | Should -BeFalse
      Test-Path $path | Should -BeFalse
      Should -Invoke Remove-PSSession -Times 1 -Exactly
    }

    It 'keeps earlier findings and fails if a later probe returns malformed output' {
      Mock Get-ServerHealthInventory { $script:inventory }
      $probe = {
        Get-HealthFinding Disk 'C:' Warn 'Low space'
        'unexpected output'
      }
      $result = Invoke-ServerHealthCheck -Server ex01 -Credential $credential -Role ManagementTools -OperationTimeoutMinutes 1 -Probe $probe
      $result.status | Should -Be fail
      $result.diagnostics[-2].Detail | Should -Be 'Low space'
      $result.diagnostics[-1].Category | Should -Be Diagnostics
      Should -Invoke Remove-PSSession -Times 1 -Exactly
    }

    It 'warns on recent errors without requiring Mailbox services on a tools computer' {
      Mock Invoke-Command -RemoveParameterType Session {
        if ($ScriptBlock -match 'Win32_ComputerSystem') {
          [pscustomobject]@{
            Name       = 'EX01'
            TimeSource = 'dc01.corp.example.com'
            Logs       = @(
              [pscustomobject]@{
                Name   = 'Application'
                Count  = 1
                Latest = @('MSExchangeTest 500')
              }
            )
          }
        }
        elseif ($ScriptBlock -match 'Win32_LogicalDisk') {
          [pscustomobject]@{
            DeviceID  = 'C:'
            FreeSpace = 450
            Size      = 1000
          }
        }
        elseif ($ScriptBlock -notmatch 'Add-PSSnapin') {
          throw 'Unexpected inventory request'
        }
      }
      $path = Join-Path $TestDrive 'tools.jsonl'
      $reports = @(1..2 | ForEach-Object {
          & $exchangePath -Server ex01 -Credential $credential -Mode ManagementTools -OutputPath $path
        })
      $LASTEXITCODE | Should -Be 0
      $reports.Count | Should -Be 2
      @(Get-Content $path).Count | Should -Be 2
      $report = $reports[0] | ConvertFrom-Json
      $report.status | Should -Be warn
      $report.success | Should -BeTrue
      $report.diagnostics.Category | Should -Not -Contain Service
      ($report.diagnostics | Where-Object Name -EQ ExchangeSnapin).Status | Should -Be Pass
      ($report.diagnostics | Where-Object Category -EQ EventLog).Detail | Should -Match 'MSExchangeTest 500'
      Should -Invoke New-PSSession -Times 2 -Exactly
    }

    It 'preserves JSON and reports a failed append even if WinRM also failed' {
      Mock New-PSSession { throw 'WinRM unavailable' }
      $lines = @(& $exchangePath -Server ex01 -Credential $credential -OutputPath (Join-Path $TestDrive 'missing/report.jsonl'))
      $LASTEXITCODE | Should -Be 1
      $lines.Count | Should -Be 1
      $report = $lines[0] | ConvertFrom-Json
      $report.error | Should -Match 'WinRM unavailable'
      $report.diagnostics[-1].Name | Should -Be OutputPath
      $report.diagnostics[-1].Status | Should -Be Fail
    }

    It 'rejects the wrong role before invoking the directory tests' {
      Mock Invoke-Command -RemoveParameterType Session {
        [pscustomobject]@{
          Name       = 'EX01'
          DomainRole = 3
        }
      }
      $report = & $adPath -Server ex01 -Credential $credential -PassThru
      $LASTEXITCODE | Should -Be 1
      $report.diagnostics[-1].Name | Should -Be DomainRole
      Should -Invoke Invoke-Command -Times 1 -Exactly
    }

    It 'fails on an empty probe instead of returning a pass' {
      Mock Get-ServerHealthInventory { $script:inventory }
      $result = Invoke-ServerHealthCheck -Server ex01 -Credential $credential -Role ManagementTools -OperationTimeoutMinutes 1 -Probe {}
      $result.status | Should -Be 'fail'
      $result.error | Should -Match 'no results'
    }

    It 'warns about unreadable logs, time errors and a local clock' {
      $inventory.Logs = @(@{
          Name    = 'DNS Server'
          Problem = 'access denied'
        })
      $inventory.TimeSource = 'Local CMOS Clock'
      $rows = Get-ServerHealthFinding $inventory ManagementTools
      @($rows | Where-Object Status -EQ Warn).Count | Should -Be 2
      $inventory.TimeError = 'exit code 5'
      (Get-ServerHealthFinding $inventory ManagementTools | Where-Object Category -EQ Time).Detail | Should -Match 'exit code 5'
    }

    It 'treats missing required and stopped automatic services as failures and disabled optional services as skipped' {
      $inventory.Services = @(
        @{
          Name      = 'MSExchangePOP3'
          State     = 'Stopped'
          StartMode = 'Disabled'
        }
        @{
          Name      = 'MSExchangeIMAP4'
          State     = 'Stopped'
          StartMode = 'Manual'
        }
        @{
          Name      = 'MSExchangeIS'
          State     = 'Stopped'
          StartMode = 'Disabled'
        }
        @{
          Name      = 'MSExchangeExtra'
          State     = 'Stopped'
          StartMode = 'Auto'
        }
      )

      $rows = Get-ServerHealthFinding $inventory Full
      @($rows | Where-Object Status -EQ Skipped).Count | Should -Be 2
      ($rows | Where-Object Name -EQ MSExchangeIS).Status | Should -Be Fail
      ($rows | Where-Object Name -EQ MSExchangeExtra).Status | Should -Be Fail
      ($rows | Where-Object Name -EQ W3SVC).Detail | Should -Be Missing
    }
  }

  Context 'Domain controller' {
    It 'requires evidence of every requested dcdiag test' {
      $run = @{
        ExitCode = 0
        Lines    = @('DC01 passed test Advertising')
      }
      $names = @('Advertising', 'DNS')
      (Get-DcdiagFinding $run $names).Status | Should -Be Warn
      $run.Lines += 'DC01 passed test DNS'
      (Get-DcdiagFinding $run $names).Status | Should -Be Pass
      $run.Lines += 'corp.example.com failed test DNS'
      (Get-DcdiagFinding $run $names).Status | Should -Be Fail
      $run.Lines = 'DC01 passed test Advertising'
      (Get-DcdiagFinding $run Advertising).Status | Should -Be Pass
      $run.Lines = @()
      (Get-DcdiagFinding $run $names).Status | Should -Be Fail
    }

    It 'fails dcdiag on nonzero exit even with positive output' {
      $run = @{
        ExitCode = 1
        Lines    = @('DC01 passed test Services')
      }
      (Get-DcdiagFinding $run Services).Status | Should -Be Fail
    }

    It 'requires inbound evidence when another writable controller exists' {
      $directory = @{
        Domain          = 'corp.example.com'
        Forest          = 'corp.example.com'
        Domains         = 1
        Controllers     = 2
        DomainPartition = 'DC=corp,DC=example,DC=com'
        ExpectsInbound  = $true
      }
      $rows = Get-DirectoryFinding $directory 'dc01.corp.example.com'
      ($rows | Where-Object Name -EQ Inbound).Status | Should -Be Fail

      $directory.Inbound = @(
        @{
          Partition                      = $directory.DomainPartition
          Partner                        = 'dc02'
          LastReplicationSuccess         = Get-Date
          LastReplicationResult          = 0
          ConsecutiveReplicationFailures = 0
        }
      )
      $rows = Get-DirectoryFinding $directory 'dc01.corp.example.com'
      ($rows | Where-Object Name -EQ Inbound).Status | Should -Be Pass

      $directory.Inbound[0].Partition = 'CN=Configuration,DC=corp,DC=example,DC=com'
      $rows = Get-DirectoryFinding $directory 'dc01.corp.example.com'
      @($rows | Where-Object { $_.Name -eq 'Inbound' -and $_.Status -eq 'Fail' }).Count | Should -Be 1

      $directory.Inbound[0].Partition = $directory.DomainPartition
      $directory.Inbound[0].LastReplicationResult = 5
      $rows = Get-DirectoryFinding $directory 'dc01.corp.example.com'
      ($rows | Where-Object Name -EQ Inbound).Status | Should -Be Fail
    }

    It 'distinguishes single-domain and multi-domain FSMO ownership' {
      $directory = @{
        Domain               = 'corp.example.com'
        Forest               = 'example.com'
        Controllers          = 1
        Domains              = 2
        SchemaMaster         = 'root.example.com'
        DomainNamingMaster   = 'root.example.com'
        PDCEmulator          = 'dc01.corp.example.com'
        RIDMaster            = 'dc01.corp.example.com'
        InfrastructureMaster = 'dc01.corp.example.com'
      }

      $rows = Get-DirectoryFinding $directory 'dc01.corp.example.com'
      @($rows | Where-Object Status -EQ Fail).Count | Should -Be 0
      $directory.Domains = 1
      $directory.RIDMaster = ''
      $directory.Failures = @('peer')
      $rows = Get-DirectoryFinding $directory 'dc01.corp.example.com'
      @($rows | Where-Object Status -EQ Fail).Count | Should -Be 4
    }
  }

  Context 'Exchange Mailbox' {
    BeforeEach {
      Mock Import-PSSession -RemoveParameterType Session { [psmoduleinfo]::new($false) }
      Mock Remove-Module {}
      Mock Get-WinkitHealthExchangeServer {
        @{
          Name                = 'EX01'
          ServerRole          = 'Mailbox'
          AdminDisplayVersion = '15.2'
        }
      }
      Mock Get-WinkitHealthMailboxDatabase {
        [pscustomobject]@{
          Name    = 'DB1'
          Mounted = $true
        }
      }
    }

    It 'connects by Kerberos, verifies identity and cleans up the proxy' {
      $rows = Get-ExchangeRoleFinding $inventory $credential
      ($rows | Where-Object Category -EQ Database).Detail | Should -Match '1 of 1'
      Should -Invoke New-PSSession -Times 1 -Exactly -ParameterFilter {
        $ConfigurationName -eq 'Microsoft.Exchange' -and $Authentication -eq 'Kerberos' -and
        $ConnectionUri[0].Host -eq 'ex01.corp.example.com'
      }
      Should -Invoke Remove-PSSession -Times 1 -Exactly
      Should -Invoke Remove-Module -Times 1 -Exactly
    }

    It 'rejects a response for another server before querying databases' {
      Mock Get-WinkitHealthExchangeServer {
        @{
          Name                = 'EX02'
          ServerRole          = 'Mailbox'
          AdminDisplayVersion = '15.2'
        }
      }
      $rows = Get-ExchangeRoleFinding $inventory $credential
      ($rows | Where-Object Category -EQ Server).Status | Should -Be Fail
      Should -Invoke Get-WinkitHealthMailboxDatabase -Times 0
    }

    It 'reports database query errors separately from endpoint failures' {
      Mock Get-WinkitHealthMailboxDatabase { throw 'query denied' }
      $rows = Get-ExchangeRoleFinding $inventory $credential
      ($rows | Where-Object Category -EQ ManagementShell).Status | Should -Be Pass
      ($rows | Where-Object Category -EQ Database).Detail | Should -Match 'query denied'
      Should -Invoke Remove-PSSession -Times 1 -Exactly
    }

    It 'warns about dismounted or unknown databases' {
      Mock Get-WinkitHealthMailboxDatabase {
        [pscustomobject]@{
          Name    = 'DB1'
          Mounted = $false
        }
        [pscustomobject]@{
          Name    = 'DB2'
          Mounted = 'False'
        }
      }
      $row = Get-ExchangeRoleFinding $inventory $credential | Where-Object Category -EQ Database
      $row.Status | Should -Be Warn
      $row.Detail | Should -Match '0 of 2.*DB1, DB2'
    }

    It 'checks raw free space before rounding and warns on missing disk data' {
      Mock Invoke-Command -RemoveParameterType Session {
        @{
          DeviceID  = 'C:'
          FreeSpace = 1499
          Size      = 10000
        }
      }
      (Get-ExchangeDiskFinding 'test').Status | Should -Be Warn
      Mock Invoke-Command -RemoveParameterType Session {}
      (Get-ExchangeDiskFinding 'test').Status | Should -Be Warn
    }

    It 'identifies old events without concealing them after a restart' {
      $inventory.Logs = @(
        [pscustomobject]@{
          Name      = 'Application'
          Count     = 3
          SinceBoot = 0
          Latest    = @('MSExchangeTest 500')
        }
      )
      $row = Get-ServerHealthFinding $inventory ManagementTools | Where-Object Category -EQ EventLog
      $row.Status | Should -Be Warn
      $row.Detail | Should -Match '3 errors.*0 of those occurred since startup'
    }

    It 'surfaces CVE findings even if the Microsoft process succeeded' {
      $run = @{
        ComputerName = 'EX01'
        Finished     = $true
        ExitCode     = 0
        Reports      = @('HealthChecker-EX01-20261218110847.txt')
        CveCount     = 2
      }
      $row = Get-HealthCheckerFinding -Run $run -Directory 'C:\Temp\checker' -TimeoutMinutes 1
      $row.Status | Should -Be Warn
      $row.Detail | Should -Match '2 distinct CVEs.*HealthChecker-EX01'
    }

    It 'reports the local fallback when the checker cannot reconnect to Exchange PowerShell' {
      $run = @{
        Finished    = $true
        ShellFailed = $true
        ExitCode    = 0
        Reports     = @()
      }
      $row = Get-HealthCheckerFinding -Run $run -Directory 'C:\Temp\checker' -TimeoutMinutes 1
      $row.Status | Should -Be Fail
      $row.Detail | Should -Match 'LocalHealthCheckerPath.*HealthChecker.ps1'
    }

    It 'previews the local checker without downloading, opening a session or running a process' {
      Mock Invoke-WebRequest {}
      Mock Start-Process {}
      $result = & $exchangePath -LocalHealthCheckerPath 'C:\Audit\HealthChecker.ps1' -DryRun -PassThru
      $LASTEXITCODE | Should -Be 0
      $result.diagnostics.Count | Should -Be 1
      $result.diagnostics[0].Status | Should -Be Skipped
      Should -Invoke Invoke-WebRequest -Times 0
      Should -Invoke New-PSSession -Times 0
      Should -Invoke Start-Process -Times 0
    }

    It 'leaves an unsigned local checker untouched and refuses to launch it' {
      $path = Join-Path $TestDrive 'HealthChecker.ps1'
      Set-Content -LiteralPath $path -Value 'untrusted'
      Mock Get-AuthenticodeSignature { @{ Status = 'NotSigned' } }
      Mock Invoke-WebRequest {}
      Mock Start-Process {}
      $result = & $exchangePath -LocalHealthCheckerPath $path -PassThru
      $LASTEXITCODE | Should -Be 1
      $result.diagnostics[0].Detail | Should -Match 'signature'
      Get-Content -LiteralPath $path | Should -Be 'untrusted'
      Should -Invoke Invoke-WebRequest -Times 0
      Should -Invoke Start-Process -Times 0
    }

    It 'never downloads the optional tool in preview' {
      Mock Invoke-WebRequest {}
      (Invoke-ExchangeHealthChecker 'test' 'ex01' 1 -WhatIf).Status | Should -Be Skipped
      Should -Invoke Invoke-WebRequest -Times 0
    }

    It 'requires a clean Health Checker exit and a fresh report (<Scenario>)' -ForEach @(
      @{
        Scenario = 'success'
        Finished = $true
        Code     = 0
        Report   = 'HealthChecker-EX01-20261218110847.txt'
        Expected = 'Pass'
      }
      @{
        Scenario = 'fully qualified name'
        Finished = $true
        Code     = 0
        Report   = 'HealthChecker-EX01.corp.example.com-20261218110847.xml'
        Expected = 'Pass'
      }
      @{
        Scenario = 'debug files and other servers'
        Finished = $true
        Code     = 0
        Report   = @('HealthChecker-Debug_20261218110847.txt', 'HealthChecker-EX012-20261218110847.xml')
        Expected = 'Fail'
      }
      @{
        Scenario = 'no report'
        Finished = $true
        Code     = 0
        Report   = $null
        Expected = 'Fail'
      }
      @{
        Scenario = 'process error'
        Finished = $true
        Code     = 1
        Report   = 'HealthChecker-EX01-20261218110847.txt'
        Expected = 'Fail'
      }
      @{
        Scenario = 'timeout'
        Finished = $false
        Code     = $null
        Report   = $null
        Expected = 'Warn'
      }
    ) {
      $run = [pscustomobject]@{
        ComputerName = 'EX01'
        Finished     = $Finished
        ExitCode     = $Code
        Reports      = $Report
      }
      $row = Get-HealthCheckerFinding -Run $run -Directory 'C:\Temp\new-directory' -TimeoutMinutes 1
      $row.Status | Should -Be $Expected
    }

    It 'rejects unsigned payloads before creating any remote directory' {
      Mock Invoke-WebRequest { Set-Content -LiteralPath $OutFile -Value 'test' }
      Mock Get-AuthenticodeSignature { @{ Status = 'NotSigned' } }
      Mock Invoke-Command {} -RemoveParameterType Session
      $row = Invoke-ExchangeHealthChecker 'test' 'ex01' 1
      $row.Status | Should -Be Fail
      $row.Detail | Should -Match 'signature'
      Should -Invoke Invoke-Command -Times 0
    }
  }
}
