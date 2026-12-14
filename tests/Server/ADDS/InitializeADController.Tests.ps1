#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Initialize-ADController phase sequencing' {
  It 'returns only a failed validation envelope when the connection fails' {
    $entryPoint = Join-Path $PSScriptRoot '../../../scripts/Server/ADDS/Initialize-ADController.ps1'
    Mock Get-Item { [pscustomobject]@{ Value = '192.0.2.10' } } -ParameterFilter {
      $Path -eq 'WSMan:\localhost\Client\TrustedHosts'
    }
    Mock New-PSSession { throw 'Simulated WinRM failure' }
    Mock Invoke-Command { throw 'Unexpected remote operation' }
    $secret = (New-Object System.Security.SecureString)
    $parameters = @{
      Server                        = '192.0.2.10'
      Credential                    = [pscredential]::new('LAB\Administrator', $secret)
      DomainName                    = 'lab.test'
      DomainNetbiosName             = 'LAB'
      SafeModeAdministratorPassword = $secret
    }

    $phases = @(& $entryPoint @parameters)

    $LASTEXITCODE | Should -Be 1
    $phases.Count | Should -Be 1
    $phases[0].phase | Should -Be 'validate'
    $phases[0].success | Should -BeFalse
    Should -Invoke New-PSSession -Times 1 -Exactly
    Should -Invoke Invoke-Command -Times 0
  }
}

Describe 'DC reboot over WinRM' {
  BeforeAll {
    Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3
    $path = Join-Path $PSScriptRoot '../../../scripts/Server/ADDS/Initialize-ADController.ps1'
    $tokens = $null
    $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
    foreach ($definition in $ast.EndBlock.Statements) {
      if ($definition -is [Management.Automation.Language.FunctionDefinitionAst] -and
        $definition.Name -in 'Get-ForestInstallationParameter', 'Invoke-RebootTarget', 'Write-PhaseEnvelope', 'Get-RedactedError') {
        Set-Item -Path ("Function:" + $definition.Name) -Value $definition.Body.GetScriptBlock()
      }
    }
  }

  It 'uses identical forest and domain levels only when explicitly selected' {
    $script:SafeModeAdministratorPassword = [securestring]::new()
    $DomainName = 'lab.example.com'
    $script:DomainNetbiosName = 'LAB'
    $script:FunctionalLevel = 'Default'
    $settings = Get-ForestInstallationParameter
    $settings.ContainsKey('ForestMode') | Should -BeFalse
    $settings.ContainsKey('DomainMode') | Should -BeFalse

    $script:FunctionalLevel = '2016'
    $settings = Get-ForestInstallationParameter
    $settings.ForestMode | Should -Be 'WinThreshold'
    $settings.DomainMode | Should -Be 'WinThreshold'
    $settings.DomainName | Should -Be $DomainName
    $settings.SafeModeAdministratorPassword | Should -BeOfType ([securestring])
    $settings.NoRebootOnCompletion | Should -BeTrue
  }

  It 'requests the restart with the original administrator and waits for a new boot using the domain administrator' {
    $script:Server = '192.0.2.10'
    $secret = [securestring]::new()
    $script:Credential = [pscredential]::new('CORE\Administrator', $secret)
    $domainAdmin = [pscredential]::new('LAB\Administrator', $secret)
    $script:bootProbes = 0

    Mock Start-Sleep {}
    Mock Invoke-Command {
      if ($Credential.UserName -eq 'CORE\Administrator') {
        return 100
      }
      $script:bootProbes++
      if ($script:bootProbes -eq 1) {
        return 100
      }
      return 200
    }

    $result = Invoke-RebootTarget -DomainCredential $domainAdmin -Confirm:$false

    $result.success | Should -BeTrue
    Should -Invoke Invoke-Command -Exactly -Times 1 -ParameterFilter { $Credential.UserName -eq 'CORE\Administrator' }
    Should -Invoke Invoke-Command -Exactly -Times 2 -ParameterFilter { $Credential.UserName -eq 'LAB\Administrator' }
  }
}
