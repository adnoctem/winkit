#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'AutoDNS change authorization' {
  BeforeAll {
    $script:dnsScriptPath = Join-Path $PSScriptRoot '../../scripts/Administration/Update-AutoDNSZones.ps1'
    $script:dnsCredential = [pscredential]::new('fixture', [Security.SecureString]::new())
    $config = Join-Path $TestDrive 'zones.json'
    Set-Content -LiteralPath $config -Value '{"origin":"example.invalid","wwwInclude":true}'
  }

  BeforeEach {
    Mock Start-Sleep {}
    Mock Invoke-RestMethod {
      @{
        status = @{ type = 'SUCCESS' }
        data   = @([pscustomobject]@{
            wwwInclude        = $false
            virtualNameServer = 'ns.example.invalid'
            resourceRecords   = @([pscustomobject]@{ ttl = 7200 })
          })
      }
    }
    Mock Read-Host { 'no' }
  }

  It 'detects a standalone boolean change and sends zero writes during native WhatIf' {
    $result = & $script:dnsScriptPath -Credential $script:dnsCredential -Config $config -WhatIf -PassThru
    $result.Status | Should -Be 'DryRun'
    $result.Changes | Should -Match 'wwwInclude'
    Should -Invoke Invoke-RestMethod -ParameterFilter { $Method -eq 'PUT' } -Times 0 -Exactly
    Should -Invoke Read-Host -Times 0 -Exactly
  }

  It 'drops a plan when the operator declines the high TTL warning' {
    $null = & $script:dnsScriptPath -Credential $script:dnsCredential -Config $config
    Should -Invoke Read-Host -Times 1 -Exactly
    Should -Invoke Invoke-RestMethod -ParameterFilter { $Method -eq 'PUT' } -Times 0 -Exactly
  }

  It 'writes the confirmed standalone change and returns only the result object' {
    $result = @(& $script:dnsScriptPath -Credential $script:dnsCredential -Config $config -Force -PassThru)
    $result.Count | Should -Be 1
    $result[0].Status | Should -Be 'Updated'
    Should -Invoke Invoke-RestMethod -ParameterFilter { $Method -eq 'PUT' } -Times 1 -Exactly
  }
}
