#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Hosts block ownership' {
  BeforeAll {
    $script:start = '# ---- winkit managed blocklist ----'
    $script:end = '# ---- end winkit managed blocklist ----'
    $script:hostsPath = Join-Path $TestDrive 'hosts'
    $fixture = Join-Path $TestDrive 'Set-HostsBlocklist.ps1'
    $source = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '../scripts/Privacy/Set-HostsBlocklist.ps1'))
    $source = $source.Replace('$env:SystemRoot\System32\drivers\etc', '$PSScriptRoot')
    $source = $source -replace '(?im)^#Requires -RunAsAdministrator\s*$', ''
    $source = $source.Replace('Write-OperationResultLog', 'Write-FixtureResultLog')
    Set-Content -LiteralPath $fixture -Value $source -Encoding UTF8
    function Write-FixtureResultLog {}
  }

  It 'preserves unrelated entries when the block touches a file boundary' {
    foreach ($lines in @(@($script:start, 'managed', $script:end, 'keep'), @('keep', $script:start, 'managed', $script:end))) {
      [IO.File]::WriteAllText($script:hostsPath, ($lines -join [Environment]::NewLine))
      $null = & $fixture -Undo
      $LASTEXITCODE | Should -Be 0
      @(Get-Content -LiteralPath $script:hostsPath) | Should -Be @('keep')
    }
  }

  It 'rejects incomplete, repeated and reversed marker pairs without writing' {
    foreach ($lines in @(@($script:start, 'keep'), @($script:end, 'keep'), @($script:end, $script:start), @($script:start, $script:end, $script:end))) {
      $original = $lines -join [Environment]::NewLine
      [IO.File]::WriteAllText($script:hostsPath, $original)
      foreach ($undo in @($true, $false)) {
        $null = & $fixture -Undo:$undo
        $LASTEXITCODE | Should -Be 1
        [IO.File]::ReadAllText($script:hostsPath) | Should -BeExactly $original
      }
    }
  }
}
