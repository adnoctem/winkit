#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Exchange setup profiles' {
  BeforeAll {
    Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3
    $entryPoint = Join-Path $PSScriptRoot '../../../scripts/Server/Exchange/Initialize-ExchangeServer.ps1'
    $tokens = $null
    $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($entryPoint, [ref]$tokens, [ref]$errors)
    foreach ($definition in $ast.EndBlock.Statements) {
      if ($definition -is [Management.Automation.Language.FunctionDefinitionAst]) {
        Set-Item -Path ("Function:" + $definition.Name) -Value $definition.Body.GetScriptBlock()
      }
    }

    $script:Server = 'ex01.winkit.test'
    $script:Credential = [pscredential]::new('WINKIT\Administrator', [securestring]::new())
    $script:ExchangeMediaPath = 'C:\Media\Setup.exe'
    $script:DomainName = 'winkit.test'
    $script:OrganizationName = 'WinkitLab'
    $script:OutputPath = $null
    $script:SetupTimeoutMinutes = 1
    $script:rebootProbe = (Get-Command Get-TargetRebootBlocker).ScriptBlock
    $script:setupLauncher = (Get-Command Invoke-SetupExeStep).ScriptBlock
  }

  BeforeEach {
    $script:LocalPrepare = $false
    $script:LocalInstall = $false
    $script:PrerequisitesOnly = $false
    Mock New-TargetSession {
      $null = $Diagnostics.Add('Connected to simulated server')
      return 'simulated session'
    }
    Mock Remove-PSSession {} -RemoveParameterType Session
    Mock Get-TargetRebootBlocker {}
    Mock Test-MediaReachable { $true }
    Mock Install-ExchangeFeature { @{ Success = $true; RebootRequired = $false } }
    Mock Invoke-PrereqInstaller { @{ Success = $true } }
    Mock Invoke-UcmaInstall { $true }
    Mock Invoke-SetupExeStep { @{ Success = $true } }
  }

  It 'returns the native exit code and both console streams from a real setup job' {
    $diagnostics = [System.Collections.ArrayList]@('Connected to simulated server')
    Mock Invoke-Command -RemoveParameterType Session { & $ScriptBlock @ArgumentList }
    Mock Start-Sleep { [Threading.Thread]::Sleep(100) }

    $launch = @{
      Session     = 'simulated session'
      SetupExe    = $env:ComSpec
      Arguments   = @('/d', '/c', 'echo setup-output & echo setup-error 1>&2 & exit /b 17')
      StepName    = 'Native output probe'
      Diagnostics = $diagnostics
    }
    $result = & $script:setupLauncher @launch

    $result.ExitCode | Should -Be 17
    $result.Success | Should -BeFalse
    $result.LogExcerpt | Should -Match 'setup-output'
    $result.LogExcerpt | Should -Match 'setup-error'
  }

  It 'collects a native job locally without passing a remote session' {
    Mock Start-Sleep { [Threading.Thread]::Sleep(100) }
    $launch = @{
      RunLocally  = $true
      Session     = 'unused'
      SetupExe    = $env:ComSpec
      Arguments   = @('/d', '/c', 'echo local-output Exchange Server setup operation completed successfully & exit /b 0')
      StepName    = 'Local output probe'
      Diagnostics = [System.Collections.ArrayList]@('Local test')
    }

    $result = & $script:setupLauncher @launch
    $result.Success | Should -BeTrue
    $result.LogExcerpt | Should -Match 'local-output'
  }

  Context 'Split SE CU1 installation' {
    BeforeEach {
      $script:Mode = 'Full'
      $script:ExchangeVersion = 'SE-CU1'
      $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode
    }

    It 'reports prerequisite restarts and stops before role installation' {
      $script:PrerequisitesOnly = $true
      Mock Invoke-PrereqInstaller { @{ Success = $true; RebootRequired = $true } }

      $result = Invoke-InstallPhase
      $result.success | Should -BeTrue
      $result.rebootRequired | Should -BeTrue
      Should -Invoke Invoke-PrereqInstaller -Exactly -Times 1
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
    }

    It 'uses the current sign-in for local Mailbox Setup without repeating downloads' {
      $script:LocalInstall = $true
      Mock Assert-LocalMailboxTarget {}

      (Invoke-InstallPhase).success | Should -BeTrue
      Should -Invoke New-TargetSession -Exactly -Times 1 -ParameterFilter { $Loopback -and -not $SessionCredential }
      Should -Invoke Assert-LocalMailboxTarget -Exactly -Times 1
      Should -Invoke Invoke-PrereqInstaller -Exactly -Times 0
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 1 -ParameterFilter {
        $RunLocally -and $Arguments -contains '/Mode:Install' -and $Arguments -contains '/Roles:Mailbox' -and
        $Arguments -contains '/IAcceptExchangeServerLicenseTerms_DiagnosticDataOFF' -and
        $Arguments -contains '/InstallWindowsComponents' -and -not ($Arguments -like '/OrganizationName*')
      }
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }

    It 'stops before local Setup when the prepared organization cannot be confirmed' {
      $script:LocalInstall = $true
      Mock Assert-LocalMailboxTarget { throw 'Incorrect organization' }

      $result = Invoke-InstallPhase
      $result.success | Should -BeFalse
      $result.error | Should -Match 'Incorrect organization'
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }

    It 'rejects a combined prerequisite and finish request before connecting' {
      $parameters = @{
        Server            = $Server
        Credential        = $Credential
        Mode              = $Mode
        DomainName        = $DomainName
        OrganizationName  = $OrganizationName
        ExchangeMediaPath = $ExchangeMediaPath
        ExchangeVersion   = $ExchangeVersion
      }
      { & $entryPoint @parameters -Phase Install -PrerequisitesOnly -Finish } | Should -Throw '*without -Finish*'
    }
  }

  It 'installs SE Mailbox with the v14 runtime and URL Rewrite before Setup adds remaining features' {
    $Mode = 'Full'
    $ExchangeVersion = 'SE-CU1'
    $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode

    (Invoke-InstallPhase).success | Should -BeTrue

    Should -Invoke Install-ExchangeFeature -Exactly -Times 1 -ParameterFilter { $Features -contains 'Web-Server' }
    Should -Invoke Invoke-PrereqInstaller -Exactly -Times 1 -ParameterFilter {
      $Installers.Count -eq 2 -and $Installers.ContainsKey('VCRedistV14x64') -and $Installers.ContainsKey('UrlRewrite')
    }
    Should -Invoke Invoke-SetupExeStep -Exactly -Times 1 -ParameterFilter {
      $Arguments -contains '/Mode:Install' -and $Arguments -contains '/Roles:Mailbox' -and $Arguments -contains '/InstallWindowsComponents'
    }
    Should -Invoke Invoke-UcmaInstall -Exactly -Times 0
  }

  It 'skips forest preparation and installs only the SE Management Tools prerequisites' {
    $Mode = 'ManagementTools'
    $ExchangeVersion = 'SE-CU1'
    $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode

    (Invoke-PreparePhase).success | Should -BeTrue
    Should -Invoke New-TargetSession -Exactly -Times 0
    (Invoke-InstallPhase).success | Should -BeTrue

    Should -Invoke Install-ExchangeFeature -Exactly -Times 1 -ParameterFilter {
      $Features.Count -eq 2 -and $Features -contains 'Web-Mgmt-Console' -and $Features -contains 'Web-Metabase'
    }
    Should -Invoke Invoke-PrereqInstaller -Exactly -Times 1 -ParameterFilter {
      $Installers.Count -eq 1 -and $Installers.ContainsKey('VCRedistV14x64')
    }
    Should -Invoke Invoke-SetupExeStep -Exactly -Times 1 -ParameterFilter {
      $Arguments -contains '/Roles:ManagementTools' -and $Arguments -notcontains '/InstallWindowsComponents'
    }
    Should -Invoke Invoke-UcmaInstall -Exactly -Times 0
  }

  It 'stops before schema preparation when the AD tools require a reboot' {
    $Mode = 'Full'
    $ExchangeVersion = 'SE-CU1'
    $script:ConfirmSchemaExtension = $true
    $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode
    Mock Install-ExchangeFeature { @{ Success = $true; RebootRequired = $true } }
    Mock Invoke-Command -RemoveParameterType Session {
      @{
        Controller = 'dc.winkit.test'
        Domains    = @('winkit.test')
      }
    }

    $result = Invoke-PreparePhase

    $result.success | Should -BeFalse
    $result.rebootRequired | Should -BeTrue
    Should -Invoke Install-ExchangeFeature -Exactly -Times 1 -ParameterFilter { $Features -contains 'RSAT-ADDS' }
    Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
  }

  Context 'directory preparation identity' {
    BeforeEach {
      $script:Mode = 'Full'
      $script:ExchangeVersion = 'SE-CU1'
      $script:ConfirmSchemaExtension = $true
      $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode
    }

    It 'stops Prepare before directory or feature changes when the reboot check is <state>' -TestCases @(
      @{ state = 'pending'; pending = $true; expected = 'CBS RebootPending' }
      @{ state = 'unavailable'; pending = $false; expected = 'Could not verify.*reboot status' }
    ) {
      param(
        [string]
        $state,

        [bool]
        $pending,

        [string]
        $expected
      )

      $script:rebootState = $state
      Mock Get-TargetRebootBlocker { & $script:rebootProbe -Session $Session -Diagnostics $Diagnostics }
      Mock Invoke-Command -RemoveParameterType Session {
        if ($script:rebootState -eq 'unavailable') {
          throw 'Reboot probe disconnected.'
        }
        & $ScriptBlock
      }
      Mock Test-Path { $LiteralPath -eq 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending' } -ParameterFilter {
        $LiteralPath -like 'HKLM:*'
      }
      Mock Get-ItemProperty {} -ParameterFilter { $Path -like 'HKLM:*' }
      Mock Get-CimInstance {}

      $result = Invoke-PreparePhase

      $result.success | Should -BeFalse
      $result.rebootRequired | Should -Be $pending
      $result.error | Should -Match $expected
      ($result.diagnostics | Where-Object Source -EQ 'PendingReboot').Status | Should -Be 'Failed'
      Should -Invoke Invoke-Command -Exactly -Times 1
      Should -Invoke Install-ExchangeFeature -Exactly -Times 0
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }

    It 'reports an unreadable directory before changing features or schema' {
      Mock Invoke-Command -RemoveParameterType Session { throw 'Directory sign-in failed' }

      $result = Invoke-PreparePhase

      $result.success | Should -BeFalse
      $result.error | Should -Match 'Directory sign-in failed'
      $result.error | Should -Match 'LocalPrepare'
      Should -Invoke Install-ExchangeFeature -Exactly -Times 0
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }

    It 'distinguishes an unreadable domain list from a verified foreign domain' -TestCases @(
      @{ domains = @(); expectedError = 'no readable domain partitions' }
      @{ domains = @('other.test'); expectedError = 'is absent from the domain partitions' }
    ) {
      param($domains, $expectedError)

      $script:directoryDomains = $domains
      Mock Invoke-Command -RemoveParameterType Session {
        @{
          Controller = 'dc.winkit.test'
          Domains    = $script:directoryDomains
        }
      }

      $result = Invoke-PreparePhase

      $result.success | Should -BeFalse
      $result.error | Should -Match $expectedError
      Should -Invoke Install-ExchangeFeature -Exactly -Times 0
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
    }

    It 'checks the existing organization before invoking Setup' {
      Mock Invoke-Command -RemoveParameterType Session {
        @{
          Controller   = 'dc.winkit.test'
          Domains      = @('winkit.test')
          Organization = 'DifferentOrg'
        }
      }

      $result = Invoke-PreparePhase
      $result.success | Should -BeFalse
      $result.error | Should -Match 'DifferentOrg'

      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
    }

    It 'retains all preparation steps for a <case> forest' -TestCases @(
      @{ case = 'new'; existing = $null; includeName = $true }
      @{ case = 'previously prepared'; existing = 'WinkitLab'; includeName = $false }
    ) {
      $script:existingOrg = $existing
      Mock Invoke-Command -RemoveParameterType Session {
        # Reproduce the remoting round trip when a new forest returns no name.
        $directory = [pscustomobject]@{
          Controller   = 'dc.winkit.test'
          Domains      = @('root.test', 'winkit.test')
          Organization = if ($script:existingOrg) { $script:existingOrg }
        }

        $xml = [Management.Automation.PSSerializer]::Serialize($directory)
        [Management.Automation.PSSerializer]::Deserialize($xml)
      }
      $script:LocalPrepare = $true

      (Invoke-PreparePhase).success | Should -BeTrue

      Should -Invoke New-TargetSession -Exactly -Times 1 -ParameterFilter { $Loopback -and -not $SessionCredential }
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 3
      Should -Invoke Invoke-SetupExeStep -Exactly -Times 1 -ParameterFilter {
        $StepName -eq '/PrepareAD' -and ([bool]($Arguments -like '/OrganizationName:*') -eq $includeName)
      }
    }

    It 'requires schema confirmation for local preparation before opening a session' {
      $result = & $entryPoint -LocalPrepare -DomainName $DomainName -OrganizationName $OrganizationName -ExchangeMediaPath $ExchangeMediaPath

      $result.success | Should -BeFalse
      $result.phase | Should -Be 'prepare'
      $result.error | Should -Match 'ConfirmSchemaExtension'
    }
  }

  It 'retains the CU14 Mailbox prerequisites' {
    $Mode = 'Full'
    $ExchangeVersion = '2019-CU14'
    $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode

    (Invoke-InstallPhase).success | Should -BeTrue
    Should -Invoke Invoke-UcmaInstall -Exactly -Times 1
    Should -Invoke Invoke-PrereqInstaller -Exactly -Times 1 -ParameterFilter {
      $Installers.ContainsKey('VCRedist2012x64') -and $Installers.ContainsKey('VCRedist2013x64')
    }
    Should -Invoke Invoke-SetupExeStep -Exactly -Times 1 -ParameterFilter {
      $Arguments -contains '/Roles:Mailbox' -and $Arguments -notcontains '/InstallWindowsComponents'
    }
  }

  Context 'Exchange verification' {
    BeforeAll {
      function Get-WinkitVerifyExchangeServer {
        param(
          [string]
          $Identity
        )
        throw "Unexpected unmocked Exchange server query for $Identity."
      }

      function Get-WinkitVerifyMailboxDatabase {
        param(
          [string]
          $Server,

          [switch]
          $Status
        )
        throw "Unexpected unmocked database query for $Server (Status=$Status)."
      }
    }

    BeforeEach {
      $script:Mode = 'Full'
      $script:serviceState = 'Running'
      Mock Invoke-Command -RemoveParameterType Session {
        @{
          Name     = 'EX01'
          Fqdn     = 'ex01.winkit.test'
          Services = @(@{ Name = 'MSExchangeTransport'; Status = $script:serviceState })
        }
      }
      Mock New-PSSession { 'exchange session' }
      Mock Import-PSSession -RemoveParameterType Session { [psmoduleinfo]::new($false) }
      Mock Remove-Module {}
      Mock Get-WinkitVerifyExchangeServer { @{ Name = 'EX01'; AdminDisplayVersion = '15.2'; ServerRole = 'Mailbox' } }
      Mock Get-WinkitVerifyMailboxDatabase { @{ Name = 'DB1'; Mounted = $true } }
    }

    It 'queries the Exchange endpoint by DNS name with Kerberos and reports a mounted database' {
      $result = Invoke-VerifyPhase

      $result.success | Should -BeTrue
      ($result.diagnostics | Where-Object Target -EQ 'MailboxDatabases').Detail | Should -Be '1 of 1 databases mounted.'
      Should -Invoke New-PSSession -Exactly -Times 1 -ParameterFilter {
        $ConfigurationName -eq 'Microsoft.Exchange' -and $Authentication -eq 'Kerberos' -and
        $ConnectionUri[0].Host -eq 'ex01.winkit.test' -and $Credential -eq $script:Credential
      }
      Should -Invoke Get-WinkitVerifyMailboxDatabase -Exactly -Times 1 -ParameterFilter { $Server -eq 'EX01' -and $Status }
      Should -Invoke Remove-PSSession -Exactly -Times 2
      Should -Invoke Remove-Module -Exactly -Times 1
    }

    It 'identifies a database query error after connecting to Exchange' {
      Mock Get-WinkitVerifyMailboxDatabase { throw 'Database RPC unavailable' }

      $result = Invoke-VerifyPhase

      $result.success | Should -BeFalse
      $result.error | Should -Match 'Get-MailboxDatabase: Database RPC unavailable'
      ($result.diagnostics | Where-Object Target -EQ 'ExchangeManagementShell').Status | Should -Be 'Completed'
      Should -Invoke Remove-PSSession -Exactly -Times 2
    }

    It 'reports an endpoint connection failure and releases the WinRM session' {
      Mock New-PSSession { throw 'Kerberos endpoint unavailable' }

      $result = Invoke-VerifyPhase

      $result.success | Should -BeFalse
      $result.error | Should -Match 'ExchangeManagementShell: Kerberos endpoint unavailable'
      Should -Invoke Get-WinkitVerifyExchangeServer -Exactly -Times 0
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }

    It 'keeps service failures and dismounted database observations distinct' {
      $script:serviceState = 'Stopped'
      Mock Get-WinkitVerifyMailboxDatabase { @{ Name = 'DB1'; Mounted = $false } }

      $result = Invoke-VerifyPhase

      $result.success | Should -BeFalse
      ($result.diagnostics | Where-Object Target -EQ 'MSExchangeTransport').Status | Should -Be 'Failed'
      ($result.diagnostics | Where-Object Target -EQ 'MailboxDatabases').Status | Should -Be 'Warn'
    }

    It 'checks Management Tools without connecting to a Mailbox endpoint' {
      $script:Mode = 'ManagementTools'
      Mock Invoke-Command -RemoveParameterType Session { throw 'Snap-in registration missing' }

      $result = Invoke-VerifyPhase

      $result.success | Should -BeFalse
      $result.error | Should -Match 'ExchangeManagementShell: Snap-in registration missing'
      Should -Invoke New-PSSession -Exactly -Times 0
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }
  }

  Context 'forest functional level preflight' {
    BeforeEach {
      Mock Test-RemoteHostReachability { @{ Channels = @() } }
      Mock Invoke-Command -RemoveParameterType Session { throw 'Unexpected remote call' }
      Mock Invoke-Command -RemoveParameterType Session -ParameterFilter { -not $ArgumentList } -MockWith {
        @{
          DomainRole       = 3
          Domain           = 'child.example.test'
          DotNetRelease    = 533509
          FreeGigabytes    = 60
          SchemaAdmins     = $true
          EnterpriseAdmins = $true
        }
      }
      Mock Invoke-Command -RemoveParameterType Session -ParameterFilter { $ArgumentList -and $ArgumentList[0] -eq 'child.example.test' } -MockWith {
        $script:forestAttribute
      }
      Mock Invoke-Command -RemoveParameterType Session -ParameterFilter { $ArgumentList -and $ArgumentList[0] -is [array] } -MockWith {
        @{ Missing = @() }
      }
    }

    It 'accepts level <level> for <version> <role>' -TestCases @(
      @{ level = '6'; version = '2019-CU14'; role = 'ManagementTools' }
      @{ level = '7'; version = '2019-CU14'; role = 'ManagementTools' }
      @{ level = '6'; version = 'SE-CU1'; role = 'Full' }
      @{ level = '7'; version = 'SE-CU1'; role = 'ManagementTools' }
    ) {
      $script:forestAttribute = $level
      $script:Mode = $role
      $script:ExchangeVersion = $version
      $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $version -Mode $role

      $result = Invoke-ValidatePhase

      $result.success | Should -BeTrue
      ($result.diagnostics | Where-Object Target -EQ 'ForestFunctionalLevel').Status | Should -Be 'Completed'
      Should -Invoke Test-MediaReachable -Exactly -Times 1
    }

    It 'stops validation for <case> with a specific forest diagnostic' -TestCases @(
      @{ case = 'Server 2025'; value = '10'; message = 'Windows Server 2025 \(level 10\)'; version = 'SE-CU1' }
      @{ case = 'an older forest'; value = '5'; message = 'level 5'; version = '2019-CU14' }
      @{ case = 'an unrecognized future level'; value = '11'; message = 'level 11'; version = 'SE-CU1' }
      @{ case = 'a missing attribute'; value = $null; message = 'Could not determine'; version = 'SE-CU1' }
      @{ case = 'a malformed attribute'; value = 'unknown'; message = 'Could not determine'; version = 'SE-CU1' }
    ) {
      $script:Mode = 'Full'
      $script:ExchangeVersion = $version
      $script:forestAttribute = $value
      $script:exchangeProfile = Get-ExchangePrerequisiteProfile -Version $version -Mode $Mode

      $result = Invoke-ValidatePhase

      $result.success | Should -BeFalse
      $result.error | Should -Match $message
      ($result.diagnostics | Where-Object Target -EQ 'ForestFunctionalLevel').Status | Should -Be 'Failed'
      Should -Invoke Test-MediaReachable -Exactly -Times 0
      Should -Invoke Remove-PSSession -Exactly -Times 1
    }
  }

  It 'requires explicit schema confirmation through the <label> entry point' -TestCases @(
    @{ label = 'legacy default'; options = @{}; expected = '2019-CU14' }
    @{ label = 'SE'; options = @{ ExchangeVersion = 'SE-CU1' }; expected = 'SE-CU1' }
  ) {
    $result = & $entryPoint @options -Mode Full -Server $Server -Credential $Credential -DomainName $DomainName -OrganizationName $OrganizationName -ExchangeMediaPath $ExchangeMediaPath -Phase Prepare

    $result.success | Should -BeFalse
    $result.error | Should -Match 'ConfirmSchemaExtension'
    $result.exchangeVersion | Should -Be $expected
    $LASTEXITCODE | Should -Be 1
  }
}
