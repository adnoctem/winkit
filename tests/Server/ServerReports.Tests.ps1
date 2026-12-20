#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Server report wrappers' {
  BeforeAll {
    # Substitute only the role-specific modules on developers' workstations.
    foreach ($file in 'GPO/Get-ADGPOReplication.ps1', 'WSUS/Get-WSUSReport.ps1', 'ADDS/Get-ADGroupAudit.ps1', 'ADDS/Get-ADPasswordExpiry.ps1') {
      $source = Join-Path $PSScriptRoot "../../scripts/Server/$file"
      $copy = Join-Path $TestDrive (Split-Path $file -Leaf)
      $content = Get-Content $source | Where-Object { $_ -notmatch '^#Requires -Module |^\s*Import-Module -Name GroupPolicy\b' }
      Set-Content -LiteralPath $copy -Value $content -Encoding UTF8
    }

    function Get-ADDomainController {
      param(
        $Filter,

        $Server
      )

      if ($Filter -ne '*' -or $Server) {
        throw 'Expected default domain controller discovery'
      }

      foreach ($dc in 'DC01', 'DC02') {
        [pscustomobject]@{
          Name     = $dc
          HostName = "$dc.example.com"
        }
      }
    }

    function Get-GPO {
      param(
        [switch]
        $All,

        $Server
      )

      if (-not $All) {
        throw 'Expected enumeration of all policies'
      }

      $version = 0
      if ($Server -eq 'DC02.example.com') {
        switch ($scenario) {
          'failed' {
            throw 'unreachable'
          }
          'missing' {
            return
          }
          'unavailable' {
            $version = $null
          }
          'different' {
            $version = 1
          }
        }
      }

      [pscustomobject]@{
        DisplayName = 'Domain policy'
        Id          = 'a'
        Computer    = @{
          DSVersion     = 0
          SysvolVersion = 0
        }
        User        = @{
          DSVersion     = $version
          SysvolVersion = $version
        }
      }
    }

    function Get-WsusServer {
      param(
        [Parameter(Mandatory = $true)]
        [string]
        $Name,

        [int]
        $PortNumber
      )

      "$Name/$PortNumber"
    }

    function Get-WsusUpdate {
      param(
        $UpdateServer,

        $Classification,

        $Status
      )

      [pscustomobject]@{
        Update                     = @{
          Title                 = $UpdateServer
          KnowledgebaseArticles = @('123', '456')
          CreationDate          = [datetime]'2026-01-02'
        }
        Classification             = $Classification
        ComputersWithErrors        = 2
        ComputersNeedingThisUpdate = 5
      }
      if ($Status -ne 'FailedOrNeeded') {
        throw 'Unexpected status filter'
      }
    }

    function Get-ADUser {
      param(
        $Filter,

        $Server,

        $Properties,

        $ResultSetSize,

        $Identity
      )

      if ($Identity) {
        if ($Properties -notcontains 'LastLogon') {
          throw 'Missing last logon'
        }
      }
      elseif (-not $Filter -or $ResultSetSize -or $Properties -notcontains 'msDS-UserPasswordExpiryTimeComputed') {
        throw 'Unexpected password expiry query'
      }

      if ($Server -eq 'DC02') {
        throw 'DC unavailable'
      }

      [pscustomobject]@{
        SamAccountName                        = 'example'
        'msDS-UserPasswordExpiryTimeComputed' = [long]::MaxValue
      }
    }

    function Get-ADGroupMember {
      param(
        $Identity
      )

      if ($Identity -ne 'Example') {
        throw 'Unexpected group'
      }

      [pscustomobject]@{
        objectClass       = 'user'
        SamAccountName    = 'example'
        DistinguishedName = 'CN=Example,DC=example,DC=com'
      }
    }
  }

  It 'recognizes matching zero versions and previews without writing' {
    Set-Variable -Name scenario -Value 'equal'
    $path = Join-Path $TestDrive 'preview.csv'
    $rows = @(& "$TestDrive/Get-ADGPOReplication.ps1" -OutputPath $path -DryRun)
    $LASTEXITCODE | Should -Be 0
    $rows.Count | Should -Be 2
    $rows.InSync | Should -Not -Contain $false
    $path | Should -Not -Exist
  }

  It 'fails when controller data is <_>' -ForEach @('failed', 'missing', 'unavailable', 'different') {
    Set-Variable -Name scenario -Value $_
    $rows = @(& "$TestDrive/Get-ADGPOReplication.ps1")
    $LASTEXITCODE | Should -Be 1
    $rows.Count | Should -BeGreaterThan 0
    $rows.InSync | Should -Not -Contain $true
  }

  It 'reports a missing last-logon source' {
    $row = & "$TestDrive/Get-ADGroupAudit.ps1" -Group 'Example'
    $LASTEXITCODE | Should -Be 1
    $row.MissingControllers | Should -Be 'DC02'
  }

  It 'ignores the never-expires FILETIME sentinel' {
    $rows = @(& "$TestDrive/Get-ADPasswordExpiry.ps1")
    $LASTEXITCODE | Should -Be 0
    $rows.Count | Should -Be 0
  }

  It 'passes a complete server and port pair to WSUS by default' {
    $row = & "$TestDrive/Get-WSUSReport.ps1"
    $LASTEXITCODE | Should -Be 0
    $row.Title | Should -Be 'localhost/8530'
    $row.KnowledgeBaseArticle | Should -Be '123, 456'
    $row.ReleaseDate | Should -Be ([datetime]'2026-01-02')
    $row.ComputersWithErrors | Should -Be 2
    $row.ComputersNeedingThisUpdate | Should -Be 5
    $row.Status | Should -Be 'FailedOrNeeded'
    $row.Classification | Should -Be 'Critical'
  }
}
