#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

param (
  [switch]
  $EnableOutlook
)

# Pester discovery alone must never authorize a connection.
if (-not $EnableOutlook) {
  Describe 'Outlook integration' {
    It 'requires explicit opt-in via winkit.ps1 test -Outlook' {
      Set-ItResult -Skipped -Because 'The disposable Outlook lab was not requested.'
    }
  }
  return
}

BeforeAll {
  $ErrorActionPreference = 'Stop'
  $PSDefaultParameterValues = @{}
  . (Join-Path $PSScriptRoot 'OutlookLab.ps1')
  $script:OutlookLabRun = $null
  $inventory = Read-OutlookLabInventory
  Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force
  $library = Split-Path (Get-Command AdNoctem.Substrate.PowerShell\Connect-Outlook).ImplementingType.Assembly.Location
  Add-Type -Path (Join-Path $library 'AdNoctem.Substrate.Interop.dll')

  $script:OutlookLabRun = @{ Config = $inventory }

  # Script calls import the module again. A scoped function takes precedence
  # over the cmdlet and gives each caller its own checked COM references.
  function Connect-Outlook {
    $target = Get-OutlookLabTarget -Lab $OutlookLabRun
    if ($StoreName -cne $target) {
      throw 'An explicit scratch StoreName is required.'
    }
    $session = Connect-OutlookLabSession -Lab $OutlookLabRun
    [pscustomobject]@{
      App       = $session.Application
      Namespace = $session.Namespace
    }
  }

  if ((Get-Command Connect-Outlook).CommandType -ne 'Function') {
    throw 'The guarded Outlook connector is unavailable.'
  }
  Initialize-OutlookLabRun -Lab $script:OutlookLabRun
  $script:StoreRoot = $script:OutlookLabRun.Root

  $script:OfficeScripts = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath((Join-Path $PSScriptRoot '..\..\scripts\Office'))
  $script:Generator = Join-Path -Path $script:OfficeScripts -ChildPath 'New-TestOutlookMessage.ps1'
  $script:Optimizer = Join-Path -Path $script:OfficeScripts -ChildPath 'Optimize-Outlook.ps1'
  $script:Archiver = Join-Path -Path $script:OfficeScripts -ChildPath 'New-OutlookArchive.ps1'
  $script:Repairer = Join-Path -Path $script:OfficeScripts -ChildPath 'Repair-OutlookDataFile.ps1'

  $script:RedemptionAvailable = $false
  try {
    $_redemption = New-Object -ComObject Redemption.RDOSession
    Remove-ComObject $_redemption
    $script:RedemptionAvailable = $true
  }
  catch {
    Write-Verbose 'Redemption is not available; header-dependent assertions will be skipped.'
  }

  $script:RepairToolAvailable = $false
  try {
    $script:RepairToolAvailable = [bool](Find-OutlookRepairTool -Name ScanPST)
  }
  catch {
    Write-Verbose 'No ScanPST discovery result; repair tests will be skipped.'
  }

  function Invoke-TestArchive {
    param (
      [Parameter(Mandatory = $true)]
      [ValidateSet('copy.pst', 'move.pst', 'dated.pst')]
      [string]
      $Name,

      [switch]
      $Preview
    )

    $arguments = @{
      FolderName      = ''
      Recurse         = $true
      ArchivePath     = Get-OutlookLabFile -Lab $script:OutlookLabRun -Name $Name
      ReportDirectory = $script:OutlookLabRun.Directory
      StoreName       = Get-OutlookLabTarget -Lab $script:OutlookLabRun
      Mode            = 'Copy'
      DryRun          = $Preview
      PassThru        = $true
    }
    if ($Name -eq 'move.pst') {
      $arguments.Mode = 'Move'
    }
    if ($Name -eq 'dated.pst') {
      $arguments.StartDate = '2024-07-01'
      $arguments.EndBefore = '2025-01-01'
    }

    $summary = & $script:Archiver @arguments
    $null = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    if ($Preview) {
      Test-Path -LiteralPath $arguments.ArchivePath | Should -BeFalse
    }
    else {
      Assert-OutlookLabPath -Path $arguments.ArchivePath
    }
    if ([IO.Path]::GetDirectoryName($summary.ReportPath) -ne $arguments.ReportDirectory) {
      throw 'Unexpected archive report location.'
    }
    Assert-OutlookLabPath -Path $summary.ReportPath
    (Get-Content -LiteralPath $summary.ReportPath -Raw -Encoding UTF8 | ConvertFrom-Json).Results
  }

  function Get-TestMailCount {
    param (
      [object]
      $Folder
    )

    $_count = 0
    $_items = $Folder.Items
    $_children = $Folder.Folders
    try {
      for ($_i = 1; $_i -le $_items.Count; $_i++) {
        $_mail = $_items.Item($_i)
        try {
          if ($_mail.Class -eq 43) {
            $_count++
          }
        }
        finally {
          Remove-ComObject $_mail
        }
      }
      for ($_i = 1; $_i -le $_children.Count; $_i++) {
        $_child = $_children.Item($_i)
        try {
          $_count += Get-TestMailCount -Folder $_child
        }
        finally {
          Remove-ComObject $_child
        }
      }
    }
    finally {
      Remove-ComObject $_children $_items
    }
    return $_count
  }
}

Describe 'New-TestOutlookMessage' {
  It 'creates the requested number of deterministic items' {
    $_generatorArgs = @{
      Count          = 20
      Sort           = 'OldToNew'
      Seed           = 42
      DuplicateRatio = 0.25
      StoreName      = (Get-OutlookLabTarget -Lab $script:OutlookLabRun)
      PassThru       = $true
    }
    if ($script:RedemptionAvailable) {
      $_generatorArgs['UseRedemption'] = $true
    }

    $_results = & $script:Generator @_generatorArgs
    $_created = @($_results | Where-Object { $_.Status -eq 'Created' })
    $_created.Count | Should -Be 20
    $_created[0].Target | Should -Be 'Winkit synthetic 1 (seed 42)'
    $_created[-1].Target | Should -Be 'Winkit synthetic 20 (seed 42)'
  }
}

Describe 'Optimize-Outlook deduplication' {
  It 'walks the generated folder and counts mail items' {
    $null = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    try {
      $_folder = Get-OutlookSubFolder -ParentFolder $script:StoreRoot -Name 'WinkitTestData'
      $_items = $_folder.Items
      try {
        $_mailCount = 0
        for ($_index = 1; $_index -le $_items.Count; $_index++) {
          $_item = $_items.Item($_index)
          try {
            if ($_item.Class -eq 43) {
              $_mailCount++
            }
          }
          finally {
            Remove-ComObject $_item
          }
        }
        $_mailCount | Should -Be 20
      }
      finally {
        Remove-ComObject $_items
      }
    }
    finally {
      Remove-ComObject $_folder
    }
  }

  It 'flags exactly the seeded duplicates in a dry run' {
    $null = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    try {
      $_folder = Get-OutlookSubFolder -ParentFolder $script:StoreRoot -Name 'WinkitTestData'
      $_items = $_folder.Items
      $_headersSeen = $false
      try {
        for ($_index = 1; $_index -le $_items.Count; $_index++) {
          $_item = $_items.Item($_index)
          try {
            $_accessor = $null
            try {
              $_accessor = $_item.PropertyAccessor
              if (-not [string]::IsNullOrWhiteSpace([string]($_accessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x007D001E')))) {
                $_headersSeen = $true
              }
            }
            catch {
              Write-Verbose 'Could not read transport headers for a test item.'
            }
            finally {
              Remove-ComObject $_accessor
            }
          }
          finally {
            Remove-ComObject $_item
          }
        }
      }
      finally {
        Remove-ComObject $_items
      }

      if (-not $_headersSeen) {
        Set-ItResult -Skipped -Because 'Transport headers were not injected (install Redemption or rerun with -UseRedemption).'
        return
      }

      $_target = Get-OutlookLabTarget -Lab $script:OutlookLabRun
      $_results = & $script:Optimizer -FolderName '' -Recurse -StoreName $_target -DryRun -PassThru
      @($_results | Where-Object { $_.Action -eq 'MoveDuplicate' -and $_.Detail -eq 'DryRun' }).Count | Should -Be 5
      @($_results | Where-Object { $_.Status -eq 'Kept' }).Count | Should -Be 15
    }
    finally {
      Remove-ComObject $_folder
    }
  }

  It 'moves the seeded duplicates to the review folder' {
    $_target = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    $_results = & $script:Optimizer -FolderName '' -Recurse -StoreName $_target -Confirm:$false -PassThru
    @($_results | Where-Object { $_.Action -eq 'MoveDuplicate' -and $_.Status -eq 'Moved' }).Count | Should -Be 5
  }
}

Describe 'New-TestOutlookMessage determinism' {
  It 'seeds a deterministic Message-ID sequence with duplicates' {
    $_generatorArgs = @{
      Count            = 8
      Sort             = 'OldToNew'
      Seed             = 7
      DuplicateRatio   = 0.25
      StoreName        = (Get-OutlookLabTarget -Lab $script:OutlookLabRun)
      TargetFolderName = 'WinkitIds'
      PassThru         = $true
    }
    if ($script:RedemptionAvailable) {
      $_generatorArgs['UseRedemption'] = $true
    }

    $_results = & $script:Generator @_generatorArgs
    $_ids = @($_results | Where-Object { $_.Status -eq 'Created' } | ForEach-Object { $_.MessageId }) -join ';'
    $_ids | Should -Be '<winkit-7-1@synthetic.local>;<winkit-7-2@synthetic.local>;<winkit-7-3@synthetic.local>;<winkit-7-4@synthetic.local>;<winkit-7-5@synthetic.local>;<winkit-7-6@synthetic.local>;<winkit-7-1@synthetic.local>;<winkit-7-2@synthetic.local>'
  }
}

Describe 'New-OutlookArchive' {
  It 'previews the copy without creating a PST' {
    $_results = Invoke-TestArchive -Name 'copy.pst' -Preview
    @($_results | Where-Object { $_.Detail -eq 'DryRun' }).Count | Should -BeGreaterThan 0
  }

  It 'copies the generated mail into the archive PST' {
    $null = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    $_before = Get-TestMailCount -Folder $script:StoreRoot
    $_results = Invoke-TestArchive -Name 'copy.pst'
    @($_results | Where-Object { $_.Status -eq 'Copied' }).Count | Should -Be $_before
    Get-TestMailCount -Folder $script:StoreRoot | Should -Be $_before
    Get-OutlookLabArchiveCount -Lab $script:OutlookLabRun -Name 'copy.pst' | Should -Be $_before
  }

  It 'honours StartDate bounds when ReceivedTime was injected' {
    $_generatorArgs = @{
      Count            = 10
      Seed             = 9
      DuplicateRatio   = 0.0
      StoreName        = (Get-OutlookLabTarget -Lab $script:OutlookLabRun)
      TargetFolderName = 'WinkitDated'
      StartDate        = '2024-01-01'
      EndDate          = '2024-12-31'
      PassThru         = $true
    }
    if ($script:RedemptionAvailable) {
      $_generatorArgs['UseRedemption'] = $true
    }

    $_created = @(& $script:Generator @_generatorArgs | Where-Object { $_.Status -eq 'Created' })
    $_injected = @($_created | Where-Object { $_.HeaderInjected }).Count
    if ($_injected -eq 0) {
      Set-ItResult -Skipped -Because 'ReceivedTime injection requires Redemption (rerun with -UseRedemption).'
      return
    }

    $_results = Invoke-TestArchive -Name 'dated.pst'
    @($_results | Where-Object { $_.Status -eq 'Copied' }).Count | Should -Be 5
  }

  It 'moves the generated mail into the archive PST' {
    $null = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    $_before = Get-TestMailCount -Folder $script:StoreRoot
    $_results = Invoke-TestArchive -Name 'move.pst'
    @($_results | Where-Object { $_.Status -eq 'Moved' }).Count | Should -Be $_before
    Get-TestMailCount -Folder $script:StoreRoot | Should -Be 0
    Get-OutlookLabArchiveCount -Lab $script:OutlookLabRun -Name 'move.pst' | Should -Be $_before
  }
}

Describe 'Repair-OutlookDataFile' {
  It 'previews the repair command for the archive PST' {
    if (-not $script:RepairToolAvailable) {
      Set-ItResult -Skipped -Because 'No ScanPST.exe installation was discovered.'
      return
    }

    $null = Get-OutlookLabTarget -Lab $script:OutlookLabRun
    $_path = Get-OutlookLabFile -Lab $script:OutlookLabRun -Name 'copy.pst' -Existing
    $_results = & $script:Repairer -Path $_path -DryRun -PassThru
    @($_results | Where-Object { $_.Status -eq 'Skipped' -and $_.Detail -like 'DryRun:*' }).Count | Should -Be 1
  }
}

AfterAll {
  $lab = $script:OutlookLabRun
  if ($lab -and $lab.Session) {
    try {
      if ($lab.Root) {
        Disconnect-OutlookLabStore -Lab $lab -Namespace $lab.Session.Namespace -Root $lab.Root
      }
    }
    finally {
      Remove-ComObject $lab.Root
      $lab.Session.Dispose()
      Invoke-ComGarbageCollection
      Write-Information "Inspect retained Outlook test artifacts in $($lab.Directory)" -InformationAction Continue
    }
  }
}
