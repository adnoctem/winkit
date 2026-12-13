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
  }

  BeforeEach {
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

    $result = Invoke-PreparePhase

    $result.success | Should -BeFalse
    $result.rebootRequired | Should -BeTrue
    Should -Invoke Install-ExchangeFeature -Exactly -Times 1 -ParameterFilter { $Features -contains 'RSAT-ADDS' }
    Should -Invoke Invoke-SetupExeStep -Exactly -Times 0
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
