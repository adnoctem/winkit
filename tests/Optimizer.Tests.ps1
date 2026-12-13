#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Optimizer child results' {
  BeforeAll {
    $fixture = Join-Path $TestDrive 'Invoke-Optimizer.ps1'
    Copy-Item (Join-Path $PSScriptRoot '../scripts/Invoke-Optimizer.ps1') -Destination $fixture
    foreach ($area in 'Privacy', 'System') {
      $null = New-Item -ItemType Directory -Path (Join-Path $TestDrive $area)
    }

    $failingChild = Join-Path $TestDrive 'Privacy/Disable-DiagnosticTracking.ps1'
    @'
[CmdletBinding(SupportsShouldProcess = $true)]
param([switch]$PassThru)
if ($PassThru) {
  [pscustomobject]@{ Target = 'Fixture policy'; Status = 'Failed' }
}
exit 0
'@ | Set-Content -LiteralPath $failingChild

    $successfulChild = Join-Path $TestDrive 'System/Configure-Updates.ps1'
    @'
[CmdletBinding(SupportsShouldProcess = $true)]
param([switch]$PassThru)
if ($PassThru) {
  [pscustomobject]@{ Target = 'Fixture update'; Status = 'Completed' }
}
exit 0
'@ | Set-Content -LiteralPath $successfulChild

    function Test-Elevation { $true }
    function Write-OperationResultLog {}
  }

  It 'reports a failed child result even when the child exits successfully' {
    $rows = @(& $fixture -Profile Minimal -PassThru)
    $LASTEXITCODE | Should -Be 1
    $rows.Status | Should -Be @('Failed', 'Completed')
    $rows[0].Detail | Should -Match 'Fixture policy'
  }

  It 'stops after the child result when StopOnError is requested' {
    $rows = @(& $fixture -Profile Minimal -PassThru -StopOnError)
    $LASTEXITCODE | Should -Be 1
    $rows.Count | Should -Be 1
    $rows[0].Target | Should -Be 'Disable-DiagnosticTracking'
  }
}
