#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Replica DC orchestration' {
  BeforeAll {
    Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4
    $path = Join-Path $PSScriptRoot '../../../scripts/Server/ADDS/Add-ADController.ps1'
    $ast = [Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
    foreach ($definition in $ast.EndBlock.Statements) {
      if ($definition -is [Management.Automation.Language.FunctionDefinitionAst]) {
        Set-Item -Path ("Function:" + $definition.Name) -Value $definition.Body.GetScriptBlock()
      }
    }

    $Server = '192.0.2.22'
    $DomainName = 'ad.example'
    $secret = [securestring]::new()
    $Credential = [pscredential]::new('LAB\Administrator', $secret)
    $LocalCredential = [pscredential]::new('DC02\Administrator', $secret)
    $script:parameters = @{
      Server                        = $Server
      Credential                    = $Credential
      LocalCredential               = $LocalCredential
      DomainName                    = $DomainName
      SafeModeAdministratorPassword = $secret
      Confirm                       = $false
    }
  }

  It 'only accepts the disabled NTDS service left by clean demotion' {
    Mock Get-CimInstance {
      [pscustomobject]@{
        DomainRole = 3
        Domain     = 'ad.example'
      }
    } -ParameterFilter { $ClassName -eq 'Win32_ComputerSystem' }
    Mock Get-CimInstance {
      [pscustomobject]@{
        State     = 'Stopped'
        StartMode = 'Disabled'
      }
    } -ParameterFilter { $ClassName -eq 'Win32_Service' }
    Mock Test-Path { $false } -ParameterFilter { $LiteralPath -like '*NTDS*' }

    (Get-ReplicaRoleState).NTDSConfigured | Should -BeFalse

    Mock Test-Path { $true } -ParameterFilter { $LiteralPath -like '*ntds.dit' }
    (Get-ReplicaRoleState).NTDSConfigured | Should -BeTrue
  }

  It 'aborts after a failed join without attempting promotion or migration' {
    Mock New-PSSession { throw 'unavailable' }
    Mock Invoke-Command { throw 'unexpected' }
    $phases = @(& $path @script:parameters -Phase join -Finish -TransferFsmoRoles)
    $LASTEXITCODE | Should -Be 1
    $phases.Count | Should -Be 1
    $phases[0].phase | Should -Be 'join'
    Should -Invoke New-PSSession -Times 1 -Exactly -ParameterFilter { $Credential.UserName -eq 'DC02\Administrator' }
    Should -Invoke Invoke-Command -Times 0
  }

  It 'requires a changed boot time after an early WinRM response and switches accounts' {
    Mock Start-Sleep {}
    $script:probes = 0
    Mock Invoke-Command {
      if ($Credential.UserName -eq 'DC02\Administrator') {
        return 100
      }
      $script:probes++
      if ($script:probes -eq 1) {
        return 100
      }
      return 200
    }
    Restart-ReplicaServer -ComputerName $Server -BeforeCredential $LocalCredential -AfterCredential $Credential -Confirm:$false
    Should -Invoke Invoke-Command -Times 2 -Exactly -ParameterFilter { $Credential.UserName -eq 'LAB\Administrator' }
  }

  It 'allows domain authentication to start after a role change' {
    Mock Start-Sleep {}
    $script:attempts = 0
    Mock Invoke-Command {
      $script:attempts++
      if ($script:attempts -eq 1) {
        throw 'Access is denied.'
      }
      return 200
    }

    Wait-ReplicaRestart -ComputerName $Server -AfterCredential $Credential -Previous 100
    Should -Invoke Invoke-Command -Times 2 -Exactly
  }

  It 'stops probing after repeated authentication failures' {
    Mock Start-Sleep {}
    Mock Invoke-Command { throw 'Access is denied.' }

    { Wait-ReplicaRestart -ComputerName $Server -AfterCredential $Credential -Previous 100 } | Should -Throw '*Access is denied*'
    Should -Invoke Invoke-Command -Times 2 -Exactly
  }

  It 'does not schedule a restart in preview' {
    Mock Invoke-Command { throw 'unexpected' }
    Restart-ReplicaServer -ComputerName $Server -BeforeCredential $LocalCredential -AfterCredential $Credential -WhatIf
    Should -Invoke Invoke-Command -Times 0
  }

  It 'blocks a missing reboot result' {
    Mock Invoke-Command {}
    Test-TargetPendingReboot -Session 'isolated' | Should -BeTrue
  }

  It 'rejects demotion without explicit confirmation' {
    $script:DemoteOldController = 'dc02'
    Mock New-TargetSession { throw 'unexpected' }
    (Invoke-DemotePhase).success | Should -BeFalse
    Should -Invoke New-TargetSession -Times 0
  }

  It 'blocks demotion when any owner is unknown' {
    $script:ConfirmDemotion = $true
    $script:DemoteOldController = 'dc02'
    Mock New-TargetSession { 'isolated' }
    Mock Remove-PSSession -RemoveParameterType Session {}
    Mock Invoke-Command -RemoveParameterType Session {
      if ($ComputerName) {
        return [pscustomobject]@{
          Domain = 'ad.example'
          Name   = 'dc01'
        }
      }
      [pscustomobject]@{
        DomainRole   = 4
        ComputerName = 'dc02'
        Domain       = 'ad.example'
        Holders      = @{}
      }
    }

    { Invoke-DemotePhase -LocalAdminPassword $secret } | Should -Throw '*five operation master owners*'
    Should -Invoke Invoke-Command -Times 0 -ParameterFilter { $AsJob }
  }

  It 'verifies transfers against the remote server and requires all five owners' {
    Mock New-TargetSession { 'isolated' }
    Mock Remove-PSSession -RemoveParameterType Session {}
    Mock Invoke-Command -RemoveParameterType Session {
      $holders = @{}
      foreach ($name in 'SchemaMaster', 'DomainNamingMaster', 'PDCEmulator', 'RIDMaster', 'InfrastructureMaster') {
        $holders[$name] = 'dc02.ad.example'
      }
      [pscustomobject]@{
        Target = 'dc02.ad.example'
        Before = $holders
        After  = $holders
      }
    }
    $result = Invoke-FsmoPhase -Confirm:$false
    $result.success | Should -BeTrue
    $result.diagnostics.Count | Should -Be 5
    Should -Invoke Invoke-Command -Times 1 -ParameterFilter {
      $ScriptBlock.ToString() -notmatch '\s-Force\b' -and
      $ScriptBlock.ToString() -match 'Move-ADDirectoryServerOperationMasterRole'
    }
  }
}

Describe 'Server restart indicators' {
  BeforeAll {
    $scripts = @(
      'ADDS/Add-ADController.ps1'
      'ADDS/Initialize-ADController.ps1'
      'Exchange/Initialize-ExchangeServer.ps1'
    )
    $script:probes = foreach ($scriptFile in $scripts) {
      $path = Join-Path $PSScriptRoot "../../../scripts/Server/$scriptFile"
      $ast = [Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
      $probe = $ast.Find({
          param($node)
          $node -is [Management.Automation.Language.AssignmentStatementAst] -and
          $node.Left.Extent.Text -eq '$pendingScript'
        }, $true)
      $probe.Right.Expression.ScriptBlock.GetScriptBlock()
    }
  }

  It 'reads pending file moves as values and Windows Update restart as a key' {
    Mock Test-Path { $LiteralPath -like '*\RebootRequired' } -ParameterFilter { $LiteralPath -like 'HKLM:*' }
    Mock Get-ItemProperty {} -ParameterFilter { $Path -like 'HKLM:*' }
    Mock Get-ItemProperty {
      [pscustomobject]@{
        PendingFileRenameOperations  = @('source', '')
        PendingFileRenameOperations2 = @('')
      }
    } -ParameterFilter { $LiteralPath -like '*\Session Manager' }
    Mock Get-CimInstance {}

    $probes.Count | Should -Be 3
    foreach ($probe in $script:probes) {
      $result = & $probe
      $result.PendingReboot | Should -BeTrue
      $result.Indicators | Should -Contain 'PendingFileRenameOperations'
      $result.Indicators | Should -Not -Contain 'PendingFileRenameOperations2'
      $result.Indicators | Should -Contain 'Windows Update'
    }
  }
}
