#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Initialize-ADController phase sequencing' {
  It 'returns only a failed validation envelope when the connection fails' {
    $entryPoint = Join-Path $PSScriptRoot '../../../scripts/Server/ADDS/Initialize-ADController.ps1'
    Mock Get-Item { [pscustomobject]@{ Value = '192.0.2.10' } } -ParameterFilter {
      $Path -eq 'WSMan:\localhost\Client\TrustedHosts'
    }
    Mock New-PSSession { throw 'Simulated WinRM failure' }
    Mock Restart-Computer { throw 'Unexpected restart' }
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
    Should -Invoke Restart-Computer -Times 0
  }
}
