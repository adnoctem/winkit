#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Default profile hive lifecycle' {
  BeforeAll {
    # Keep real registry commands out of this fixture, including on an elevated runner.
    $path = Join-Path $PSScriptRoot '../scripts/Interface/Configure-Appearance.ps1'
    $fixture = Join-Path $TestDrive 'Configure-Appearance.ps1'
    $source = [IO.File]::ReadAllText($path)
    $source = $source -replace '(?im)^#Requires -Modules .+$', ''
    $source = $source -replace '(?im)^Import-Module AdNoctem.Substrate.PowerShell .+$', ''
    $source = $source.Replace('Write-Log', 'Write-FixtureLog').Replace('Set-RegistryValue', 'Get-FixtureWriteResult')
    $source = $source.Replace('New-OperationProgress', 'Get-FixtureProgress')
    Set-Content -LiteralPath $fixture -Value $source -Encoding UTF8

    function Test-Elevation { $true }
    function Write-FixtureLog {}
    function Get-FixtureProgress {}
    function Write-OperationProgress {}
    function Write-OperationResultLog {}
    function Mount-DefaultUserHive {
      $hiveFixture.Events.Add('mount')
      return 'Registry::HKEY_USERS\DefaultUser'
    }
    function Dismount-DefaultUserHive { $hiveFixture.Events.Add('unmount') }
    function Get-FixtureWriteResult {
      param($Path)
      $hiveFixture.Events.Add($Path)
      if ($hiveFixture.FailWrite) { throw 'Fixture write failure' }
      return @{ Status = 'Updated' }
    }
    function ConvertTo-RegistrySettingResult {
      $hiveFixture.Events.Add('verify')
    }
  }

  BeforeEach {
    $hiveFixture = @{
      Events    = New-Object 'System.Collections.Generic.List[string]'
      FailWrite = $false
    }
    $hiveFixture.Events.Count | Should -Be 0
  }

  It 'writes only to the default profile and verifies before unloading' {
    & $fixture -SysPrep
    $hiveFixture.Events[0] | Should -Be 'mount'
    $hiveFixture.Events[-2] | Should -Be 'verify'
    $hiveFixture.Events[-1] | Should -Be 'unmount'
    foreach ($target in $hiveFixture.Events[1..($hiveFixture.Events.Count - 3)]) {
      $target | Should -BeLike 'Registry::HKEY_USERS\DefaultUser\*'
    }
  }

  It 'releases an owned hive after a terminating write error' {
    $hiveFixture.FailWrite = $true
    { & $fixture -SysPrep } | Should -Throw '*Fixture write failure*'
    $hiveFixture.Events[-1] | Should -Be 'unmount'
  }

  It 'previews without mounting or changing the profile' {
    & $fixture -SysPrep -WhatIf
    @($hiveFixture.Events) | Should -Be @('verify')
  }
}
