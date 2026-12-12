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
    Set-Content -LiteralPath $fixture -Value $source -Encoding UTF8

    function Test-Elevation { $true }
    function Write-FixtureLog {}
    function Write-OperationResultLog {}
    function Mount-DefaultUserHive {
      $script:hiveEvents.Add('mount')
      return 'Registry::HKEY_USERS\DefaultUser'
    }
    function Dismount-DefaultUserHive { $script:hiveEvents.Add('unmount') }
    function Get-FixtureWriteResult {
      param($Path)
      $script:hiveEvents.Add($Path)
      if ($script:failHiveWrite) { throw 'Fixture write failure' }
      return @{ Status = 'Updated' }
    }
    function ConvertTo-RegistrySettingResult {

      $script:hiveEvents.Add('verify')
    }
  }

  BeforeEach {
    $script:hiveEvents = New-Object 'System.Collections.Generic.List[string]'
    $script:failHiveWrite = $false
  }

  It 'writes only to the default profile and verifies before unloading' {
    & $fixture -SysPrep
    $script:hiveEvents[0] | Should -Be 'mount'
    $script:hiveEvents[-2] | Should -Be 'verify'
    $script:hiveEvents[-1] | Should -Be 'unmount'
    foreach ($target in $script:hiveEvents[1..($script:hiveEvents.Count - 3)]) {
      $target | Should -BeLike 'Registry::HKEY_USERS\DefaultUser\*'
    }
  }

  It 'releases an owned hive after a terminating write error' {
    $script:failHiveWrite = $true
    { & $fixture -SysPrep } | Should -Throw '*Fixture write failure*'
    $script:hiveEvents[-1] | Should -Be 'unmount'
  }

  It 'previews without mounting or changing the profile' {
    & $fixture -SysPrep -WhatIf
    @($script:hiveEvents) | Should -Be @('verify')
  }
}
