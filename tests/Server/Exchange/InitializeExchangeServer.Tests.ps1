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
    $script:setupLauncher = (Get-Command Invoke-SetupExeStep).ScriptBlock
  }

  BeforeEach {
    $script:LocalPrepare = $false
    Mock New-TargetSession {
      $null = $Diagnostics.Add('Connected to simulated server')
      return 'simulated session'
    }
    Mock Remove-PSSession {} -RemoveParameterType Session
    Mock Test-TargetPendingReboot { $false }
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
    Mock Invoke-Command -RemoveParameterType Session { @{ Controller = 'dc.winkit.test' } }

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

    It 'checks the existing organization before invoking Setup' {
      Mock Invoke-Command -RemoveParameterType Session { @{ Controller = 'dc.winkit.test'; Organization = 'DifferentOrg' } }

      (Invoke-PreparePhase).success | Should -BeFalse

      Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
    }

    It 'retains all preparation steps for a <case> forest' -TestCases @(
      @{ case = 'new'; existing = $null; includeName = $true }
      @{ case = 'previously prepared'; existing = 'WinkitLab'; includeName = $false }
    ) {
      $script:existingOrg = $existing
      Mock Invoke-Command -RemoveParameterType Session { @{ Controller = 'dc.winkit.test'; Organization = $script:existingOrg } }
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
      ($result.diagnostics | Where-Object Target -eq 'ForestFunctionalLevel').Status | Should -Be 'Completed'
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
      ($result.diagnostics | Where-Object Target -eq 'ForestFunctionalLevel').Status | Should -Be 'Failed'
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
