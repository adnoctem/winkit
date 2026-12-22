#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

# No COM or installed Office required. Only synthetic metadata and empty test files.
BeforeAll {
  . (Join-Path $PSScriptRoot 'OutlookLab.ps1')

  function Remove-ComObject {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'No COM objects exist in the offline suite.')]
    param ()
  }

  function Get-FakeLabStore {
    param (
      [string]
      $Path,

      [string]
      $Id
    )

    [pscustomobject]@{
      FilePath          = $Path
      StoreID           = $Id
      DisplayName       = [IO.Path]::GetFileNameWithoutExtension($Path)
      ExchangeStoreType = 3
      IsDataFileStore   = $true
    }
  }

  function Get-FakeLabNamespace {
    param (
      [object]
      $Default
    )

    $stores = [pscustomobject]@{
      Values = [Collections.ArrayList]@($Default)
    }
    $stores | Add-Member ScriptProperty Count { $this.Values.Count }
    $stores | Add-Member ScriptMethod Item {
      param (
        [int]
        $Index
      )
      $this.Values[$Index - 1]
    }
    $ns = [pscustomobject]@{
      CurrentProfileName = 'WinkitValidation'
      Accounts           = [pscustomobject]@{ Count = 0 }
      DefaultStore       = $Default
      Stores             = $stores
      Detached           = $null
    }
    $ns | Add-Member ScriptMethod RemoveStore {
      param (
        [object]
        $Root
      )
      $this.Detached = $Root.StoreID
    }
    return $ns
  }
}

Describe 'Outlook inventory and token checks without Outlook' {
  BeforeEach {
    $script:identity = [pscustomobject]@{
      ComputerName = 'LAB-PC'
      UserSid      = 'S-1-5-21-1-2-3-1002'
      UserName     = 'LAB-PC\WinkitValidation'
      Home         = $TestDrive
      Standard     = $true
      Interactive  = $true
    }
    Mock Get-OutlookLabIdentity { $script:identity }
    $root = Join-Path $TestDrive 'WinkitOutlookLab'
    $null = [IO.Directory]::CreateDirectory($root)
    $pst = Join-Path $root 'baseline.pst'
    [IO.File]::WriteAllText($pst, '')
    $path = Join-Path $TestDrive 'outlook.local.psd1'
    $inventory = @"
@{
  ComputerName = 'LAB-PC'
  UserSid = 'S-1-5-21-1-2-3-1002'
  ProfileName = 'WinkitValidation'
  DefaultPstPath = '$($pst.Replace("'", "''"))'
  DefaultStoreId = '00112233445566778899AABBCCDDEEFF'
}
"@
    [IO.File]::WriteAllText($path, $inventory, [Text.Encoding]::UTF8)
  }

  It 'accepts a pinned disposable user and local baseline without an Outlook connection' {
    (Read-OutlookLabInventory -Path $path).DefaultPstPath | Should -Be $pst
  }

  It 'rejects a missing inventory and the unconfigured example before checking the user' {
    { Read-OutlookLabInventory -Path "$path.missing" } | Should -Throw '*Missing*'
    { Read-OutlookLabInventory -Path (Join-Path $PSScriptRoot 'outlook.example.psd1') } | Should -Throw '*Invalid inventory*'
    Should -Invoke Get-OutlookLabIdentity -Times 0
  }

  It 'rejects <Field> in the Windows identity' -ForEach @(
    @{
      Field = 'ComputerName'
      Value = 'OTHER-PC'
    }
    @{
      Field = 'UserSid'
      Value = 'S-1-5-21-1-2-3-1003'
    }
    @{
      Field = 'UserName'
      Value = 'DOMAIN\WinkitValidation'
    }
    @{
      Field = 'Standard'
      Value = $false
    }
    @{
      Field = 'Interactive'
      Value = $false
    }
  ) {
    $script:identity.$Field = $Value
    { Read-OutlookLabInventory -Path $path } | Should -Throw '*local standard user*'
  }

  It 'rejects wildcard identities, unrecognized settings and ambiguous values' {
    foreach ($invalid in @(
        $inventory.Replace('00112233445566778899AABBCCDDEEFF', '*'),
        $inventory.Replace("'WinkitValidation'", "@('Test','Other')"),
        $inventory.Replace("'WinkitValidation'", "' '"),
        $inventory.Replace('ProfileName', 'OtherProfile'),
        $inventory.Replace('@{', '@{ AllowProduction = $true;')
      )) {
      [IO.File]::WriteAllText($path, $invalid)
      { Read-OutlookLabInventory -Path $path } | Should -Throw
    }
    Should -Invoke Get-OutlookLabIdentity -Times 0
  }

  It 'rejects UNC, arbitrary folders, traversal, missing files, alternate streams and OSTs' {
    foreach ($invalidPath in @(
        '\\example.invalid\test\a.pst',
        "$TestDrive\other.pst",
        "$root\..\other.pst",
        "$root\missing.pst",
        "$root\file:stream.pst",
        "$root\file.ost"
      )) {
      [IO.File]::WriteAllText($path, $inventory.Replace($pst, $invalidPath))
      { Read-OutlookLabInventory -Path $path } | Should -Throw
    }
  }

  It 'stops at a redirected parent before inspecting the file' {
    Mock Get-Item {
      [pscustomobject]@{
        FullName      = $LiteralPath
        Attributes    = [IO.FileAttributes]::ReparsePoint
        PSIsContainer = $true
      }
    }
    { Read-OutlookLabInventory -Path $path } | Should -Throw '*without links*'
    Should -Invoke Get-Item -Times 0 -ParameterFilter { $LiteralPath -eq $pst }
  }
}

Describe 'Disposable session boundaries with simulated stores' {
  BeforeEach {
    $baseline = Join-Path $TestDrive 'baseline.pst'
    [IO.File]::WriteAllText($baseline, '')
    $default = Get-FakeLabStore $baseline ('AB' * 24)
    $ns = Get-FakeLabNamespace $default
    $script:lab = @{
      Config = @{
        DefaultStoreId = $default.StoreID
        DefaultPstPath = $baseline
        ProfileName    = 'WinkitValidation'
      }
    }
    $script:fakeSession = [pscustomobject]@{
      Namespace = $ns
      Disposed  = $false
    }
    $script:fakeSession | Add-Member ScriptMethod Dispose { $this.Disposed = $true }
    Mock Get-RunningLabOutlook { $fakeSession }

    function Add-OutlookStoreRoot {
      param (
        [object]
        $Namespace,

        [string]
        $Path
      )

      [IO.File]::WriteAllText($Path, '')
      $store = Get-FakeLabStore $Path ('CD' * 24)
      $null = $Namespace.Stores.Values.Add($store)
      $root = [pscustomobject]@{
        StoreID = $store.StoreID
        Store   = $store
      }
      $root | Add-Member ScriptProperty Name { $this.Store.DisplayName } { $this.Store.DisplayName = $args[0] }
      return $root
    }
  }

  It 'refuses a session with <Reason> before attaching any PST' -ForEach @(
    @{
      Reason = 'wrong profile'
      Change = { $ns.CurrentProfileName = 'Work' }
    }
    @{
      Reason = 'unknown accounts'
      Change = { $ns.Accounts = $null }
    }
    @{
      Reason = 'unknown count'
      Change = { $ns.Accounts.Count = $null }
    }
    @{
      Reason = 'a configured account'
      Change = { $ns.Accounts.Count = 1 }
    }
    @{
      Reason = 'an additional store'
      Change = { $null = $ns.Stores.Values.Add($default) }
    }
    @{
      Reason = 'no default'
      Change = { $ns.DefaultStore = $null }
    }
    @{
      Reason = 'a different ID'
      Change = { $default.StoreID = 'EF' * 24 }
    }
    @{
      Reason = 'the right ID at the wrong path'
      Change = { $default.FilePath = 'C:\other.pst' }
    }
    @{
      Reason = 'a non-data store'
      Change = { $default.IsDataFileStore = $false }
    }
    @{
      Reason = 'an Exchange store'
      Change = { $default.ExchangeStoreType = 0 }
    }
    @{
      Reason = 'incomplete store metadata'
      Change = { $default.ExchangeStoreType = $null }
    }
  ) {
    Mock Add-OutlookStoreRoot { throw 'Unexpected attachment' }
    . $Change
    { Initialize-OutlookLabRun -Lab $lab } | Should -Throw
    Should -Invoke Add-OutlookStoreRoot -Times 0
    $script:fakeSession.Disposed | Should -BeTrue
    $lab.Directory | Should -BeNullOrEmpty
    $ns.Detached | Should -BeNullOrEmpty
  }

  It 'pins the new scratch ID separately and detaches only that store' {
    Initialize-OutlookLabRun -Lab $lab
    Get-OutlookLabTarget -Lab $lab | Should -Be "WinkitTest-$($lab.RunId)"
    $lab.Scratch.Id | Should -Not -Be $default.StoreID
    { Disconnect-OutlookLabStore -Lab $lab -Namespace $ns -Root $default } | Should -Throw '*unverified*'
    $ns.Detached | Should -BeNullOrEmpty
    Disconnect-OutlookLabStore -Lab $lab -Namespace $ns -Root $lab.Root
    $ns.Detached | Should -Be $lab.Scratch.Id
  }

  It 'rejects the wrong attachment before renaming it' {
    Mock Add-OutlookStoreRoot {
      [pscustomobject]@{
        StoreID = $Namespace.DefaultStore.StoreID
        Store   = $Namespace.DefaultStore
        Name    = 'baseline'
      }
    }
    { Initialize-OutlookLabRun -Lab $lab } | Should -Throw '*identity*'
    $lab.Root.Name | Should -Be 'baseline'
    { Disconnect-OutlookLabStore -Lab $lab -Namespace $ns -Root $lab.Root } | Should -Throw '*unverified*'
    $ns.Detached | Should -BeNullOrEmpty
  }

  It 'refuses further work and cleanup on <Reason>' -ForEach @(
    @{
      Reason = 'profile change'
      Change = { $ns.CurrentProfileName = 'Other' }
    }
    @{
      Reason = 'account addition'
      Change = { $ns.Accounts.Count = 2 }
    }
    @{
      Reason = 'ambiguous name'
      Change = { $default.DisplayName = $lab.Scratch.Name }
    }
    @{
      Reason = 'name drift'
      Change = { $lab.Root.Name = 'Renamed' }
    }
    @{
      Reason = 'store replacement'
      Change = { $lab.Root.Store.StoreID = 'AB' * 24 }
    }
    @{
      Reason = 'file substitution'
      Change = { $lab.Root.Store.FilePath = $baseline }
    }
  ) {
    Initialize-OutlookLabRun -Lab $lab
    . $Change
    { Get-OutlookLabTarget -Lab $lab } | Should -Throw
    { Disconnect-OutlookLabStore -Lab $lab -Namespace $ns -Root $lab.Root } | Should -Throw
    $ns.Detached | Should -BeNullOrEmpty
  }

  It 'requires the generated name when a script imports Substrate again' {
    Initialize-OutlookLabRun -Lab $lab
    $script:OutlookLabRun = $lab
    $file = Join-Path $PSScriptRoot 'Outlook.Integration.Tests.ps1'
    $ast = [Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
    $guard = $ast.Find({
        param (
          $Node
        )
        $Node -is [Management.Automation.Language.FunctionDefinitionAst] -and $Node.Name -eq 'Connect-Outlook'
      }, $true)
    . ([scriptblock]::Create($guard.Extent.Text))

    $caller = Join-Path $TestDrive 'caller.ps1'
    [IO.File]::WriteAllText($caller, @'
param (
  [string]
  $StoreName
)
Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force
$command = Get-Command Connect-Outlook
if ($command.CommandType -ne 'Function' -or $command.Definition -notmatch 'Connect-OutlookLabSession') {
  throw 'The connection guard was displaced.'
}
& $command
'@)
    { & $caller } | Should -Throw '*explicit scratch*'
    { & $caller -StoreName 'baseline' } | Should -Throw '*explicit scratch*'
    (& $caller -StoreName $lab.Scratch.Name).Namespace | Should -Be $ns
    Should -Invoke Get-RunningLabOutlook -Times 2 -Exactly
  }

  It 'rejects a different session on a subsequent connection' {
    Initialize-OutlookLabRun -Lab $lab
    $script:fakeSession.Namespace = Get-FakeLabNamespace $default
    { Connect-OutlookLabSession -Lab $lab } | Should -Throw '*attached stores*'
    $script:fakeSession.Disposed | Should -BeTrue
  }

  It 'checks archive attachment ownership, ID and path before counting or detaching' {
    Initialize-OutlookLabRun -Lab $lab
    $copy = Get-OutlookLabFile -Lab $lab -Name 'copy.pst'
    [IO.File]::WriteAllText($copy, '')
    $archive = Add-OutlookStoreRoot -Namespace $ns -Path $copy
    $null = $ns.Stores.Values.Remove($archive.Store)
    $script:opened = [pscustomobject]@{
      AttachedByCall = $false
      Root           = $archive
      StoreId        = $archive.StoreID
      Path           = $copy
      Closed         = $false
    }

    function Open-OutlookPstStore {
      $null = $ns.Stores.Values.Add($script:opened.Root.Store)
      return $script:opened
    }
    function Close-OutlookPstStore {
      $script:opened.Closed = $true
    }
    function Get-TestMailCount {
      return 23
    }

    { Get-OutlookLabArchiveCount -Lab $lab -Name 'copy.pst' } | Should -Throw '*ownership*'
    $script:opened.Closed | Should -BeFalse
    $ns.Stores.Values.Remove($archive.Store)
    $script:opened.AttachedByCall = $true
    $script:opened.StoreId = $default.StoreID
    { Get-OutlookLabArchiveCount -Lab $lab -Name 'copy.pst' } | Should -Throw '*context*'
    $script:opened.Closed | Should -BeFalse
    $ns.Stores.Values.Remove($archive.Store)
    $script:opened.StoreId = $archive.StoreID
    { Get-OutlookLabArchiveCount -Lab $lab -Name 'copy.pst' } | Should -Throw '*share a StoreID*'
    $script:opened.Closed | Should -BeFalse
    $ns.Stores.Values.Remove($archive.Store)
    $archive.StoreID = 'EF' * 24
    $archive.Store.StoreID = $archive.StoreID
    $script:opened.StoreId = $archive.StoreID
    Get-OutlookLabArchiveCount -Lab $lab -Name 'copy.pst' | Should -Be 23
    $script:opened.Closed | Should -BeTrue
  }

  It 'rejects archive collisions, relative paths and a substituted run directory' {
    Initialize-OutlookLabRun -Lab $lab
    $copy = Get-OutlookLabFile -Lab $lab -Name 'copy.pst'
    [IO.File]::WriteAllText($copy, '')
    { Get-OutlookLabFile -Lab $lab -Name 'copy.pst' } | Should -Throw '*reuse*'
    { Get-OutlookLabFile -Lab $lab -Name '..\baseline.pst' } | Should -Throw
    $lab.Directory = $TestDrive
    { Get-OutlookLabTarget -Lab $lab } | Should -Throw '*run directory*'
  }
}
