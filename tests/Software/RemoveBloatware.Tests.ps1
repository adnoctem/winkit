#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Remove-Bloatware package group overrides' {
  It 'replaces selected groups and preserves unconfigured groups from <Extension>' -ForEach @(
    @{
      Extension = 'psd1'
      Content   = "@{ Default = @('Fixture.One', 'Fixture.Two'); Workstation = 'Fixture.Custom' }"
    }
    @{
      Extension = 'json'
      Content   = '{"Default":["Fixture.One","Fixture.Two"],"Workstation":"Fixture.Custom"}'
    }
  ) {
    $sourcePath = Join-Path $TestDrive "groups.$Extension"
    $exportPath = Join-Path $TestDrive "effective-$Extension.json"
    Set-Content -LiteralPath $sourcePath -Value $Content

    & (Join-Path $PSScriptRoot '../../scripts/Software/Remove-Bloatware.ps1') -Config $sourcePath -ExportTemplate -ExportPath $exportPath
    $groups = Get-Content -LiteralPath $exportPath -Raw | ConvertFrom-Json

    $groups.Default | Should -Be @('Fixture.One', 'Fixture.Two')
    @($groups.Workstation) | Should -Be @('Fixture.Custom')
    @($groups.OEM).Count | Should -BeGreaterThan 0
    $groups.PSObject.Properties.Name | Sort-Object | Should -Be @('Default', 'OEM', 'Risky', 'Workstation')
  }
}
