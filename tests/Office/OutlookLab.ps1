#Requires -Version 5.1

# Test-only helpers. Loading this file never connects to Outlook.
function Get-OutlookLabIdentity {
  $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
  try {
    # A filtered administrator token still lists the Administrators SID as deny-only.
    $groups = & "$([Environment]::SystemDirectory)\whoami.exe" /groups /fo csv /nh
    if ($LASTEXITCODE -ne 0 -or -not $groups) {
      throw 'Cannot verify Windows token groups.'
    }
    $groupIds = @($groups | ConvertFrom-Csv -Header Name, Type, Sid, Attributes | Select-Object -ExpandProperty Sid)
    [pscustomobject]@{
      ComputerName = [Environment]::MachineName
      UserSid      = $identity.User.Value
      UserName     = $identity.Name
      Home         = [Environment]::GetFolderPath('UserProfile')
      Standard     = $groupIds -contains 'S-1-16-8192' -and $groupIds -notcontains 'S-1-5-32-544'
      Interactive  = [Environment]::UserInteractive -and [Environment]::Is64BitProcess -and $groupIds -contains 'S-1-5-4'
    }
  }
  finally {
    $identity.Dispose()
  }
}

function Assert-OutlookLabPath {
  param (
    [Parameter(Mandatory = $true)]
    [string]
    $Path,

    [switch]
    $Directory
  )

  # Walk from the volume down. Do not follow a junction to inspect its target.
  $volume = [IO.Path]::GetPathRoot($Path)
  if ($volume -notmatch '\A[A-Z]:\\\z' -or [Management.Automation.WildcardPattern]::ContainsWildcardCharacters($Path) -or
    [IO.DriveInfo]::new($volume).DriveType -ne 'Fixed' -or
    $Path -cne [IO.Path]::GetFullPath($Path)) {
    throw 'Expected an absolute local path on a fixed drive.'
  }

  $current = $volume
  foreach ($part in $Path.Substring($volume.Length).Split('\')) {
    $current = [IO.Path]::Combine($current, $part)
    $item = Get-Item -LiteralPath $current -Force -ErrorAction Stop
    if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or $item.LinkType -or
      $item.FullName -ne $current -or $item.PSIsContainer -ne ($Directory -or $current -ne $Path)) {
      throw 'Lab storage must use ordinary local directories and files without links.'
    }
  }
}

function Read-OutlookLabInventory {
  param (
    [string]
    $Path = (Join-Path $PSScriptRoot 'outlook.local.psd1')
  )

  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
    throw 'Missing tests/Office/outlook.local.psd1. See tests/Office/README.md. No Outlook connection was made.'
  }
  $config = Import-PowerShellDataFile -LiteralPath $Path -ErrorAction Stop
  $keys = @('ComputerName', 'UserSid', 'ProfileName', 'DefaultPstPath', 'DefaultStoreId')
  foreach ($key in $keys) {
    if ($config[$key] -isnot [string] -or [string]::IsNullOrWhiteSpace($config[$key]) -or
      $config[$key] -cne $config[$key].Trim()) {
      throw "Expected one non-empty string for $key."
    }
  }
  if ($config.psbase.Count -ne $keys.Count -or [Management.Automation.WildcardPattern]::ContainsWildcardCharacters($config.ProfileName) -or
    $config.UserSid -notmatch '\AS-1-5-21-(\d+-){3}\d+\z' -or
    $config.DefaultStoreId -notmatch '\A(?:[0-9A-F]{2}){16,}\z') {
    throw 'Invalid inventory. Supply only the example fields, a local account SID and the complete hexadecimal StoreID.'
  }

  $identity = Get-OutlookLabIdentity
  if ($identity.ComputerName -ne $config.ComputerName -or $identity.UserSid -ne $config.UserSid -or
    -not $identity.UserName.StartsWith("$($identity.ComputerName)\", [StringComparison]::OrdinalIgnoreCase) -or
    -not $identity.Standard -or -not $identity.Interactive) {
    throw 'Use the pinned PC and local standard user in a non-elevated interactive x64 shell.'
  }

  # Fix the directory independently of the inventory. No UNC, traversal, ADS,
  # alternate drives or redirects to another user's files.
  $root = [IO.Path]::Combine($identity.Home, 'WinkitOutlookLab')
  $file = [IO.Path]::GetFileName($config.DefaultPstPath)
  if (-not $identity.Home -or $file -notmatch '\A[a-z0-9][a-z0-9 _.-]*\.pst\z' -or
    -not [string]::Equals($config.DefaultPstPath, [IO.Path]::Combine($root, $file), [StringComparison]::OrdinalIgnoreCase)) {
    throw 'The baseline PST must be directly under WinkitOutlookLab in the test user profile.'
  }
  Assert-OutlookLabPath -Path $config.DefaultPstPath
  return $config
}

function Assert-OutlookLabStore {
  param (
    [object]
    $Store,

    [hashtable]
    $Expected
  )

  if ($null -eq $Store -or $Store.StoreID -isnot [string] -or $Store.StoreID -ne $Expected.Id -or
    $Store.FilePath -isnot [string] -or -not [string]::Equals($Store.FilePath, $Expected.Path, [StringComparison]::OrdinalIgnoreCase) -or
    $Store.IsDataFileStore -isnot [bool] -or -not $Store.IsDataFileStore -or
    $null -eq $Store.ExchangeStoreType -or [int]$Store.ExchangeStoreType -ne 3 -or
    [string]::IsNullOrWhiteSpace($Store.DisplayName) -or
    ($Expected.Name -and $Store.DisplayName -cne $Expected.Name)) {
    throw 'Unexpected Outlook store identity, path, type or name.'
  }
  Assert-OutlookLabPath -Path $Expected.Path
}

function Assert-OutlookLabSession {
  param (
    [hashtable]
    $Lab,

    [object]
    $Namespace,

    [hashtable]
    $Archive
  )

  $config = $Lab.Config
  if ($null -eq $Namespace -or $Namespace.CurrentProfileName -isnot [string] -or
    -not [string]::Equals($Namespace.CurrentProfileName, $config.ProfileName, [StringComparison]::Ordinal)) {
    throw 'The active classic Outlook profile does not match the pinned test profile.'
  }

  $accounts = $null
  $default = $null
  $stores = $null
  try {
    $accounts = $Namespace.Accounts
    if ($null -eq $accounts -or $accounts.Count -isnot [int] -or $accounts.Count -ne 0) {
      throw 'The PST lab requires a profile with zero accounts.'
    }

    $baseline = @{
      Id   = $config.DefaultStoreId
      Path = $config.DefaultPstPath
    }
    $default = $Namespace.DefaultStore
    Assert-OutlookLabStore -Store $default -Expected $baseline

    $expected = @{}
    foreach ($entry in $baseline, $Lab.Scratch, $Archive) {
      if ($null -ne $entry) {
        if ($expected.ContainsKey($entry.Id)) {
          throw 'Two lab stores cannot share a StoreID.'
        }
        $expected.Add($entry.Id, $entry)
      }
    }
    $stores = $Namespace.Stores
    if ($null -eq $stores -or $stores.Count -isnot [int] -or $stores.Count -ne $expected.Count) {
      throw 'Unexpected number of attached stores. Close unrelated stores in the disposable profile.'
    }

    $count = $expected.Count
    for ($index = 1; $index -le $count; $index++) {
      $store = $stores.Item($index)
      try {
        $id = $store.StoreID
        if ($id -isnot [string] -or -not $expected.ContainsKey($id)) {
          throw 'Unapproved or duplicate Outlook StoreID.'
        }
        Assert-OutlookLabStore -Store $store -Expected $expected[$id]
        if ($Lab.Scratch.Name -and $store.DisplayName -eq $Lab.Scratch.Name -and $id -ne $Lab.Scratch.Id) {
          throw 'Ambiguous scratch store name.'
        }
        $expected.Remove($id)
      }
      finally {
        Remove-ComObject $store
      }
    }
  }
  finally {
    Remove-ComObject $stores $default $accounts
  }
}

function Get-RunningLabOutlook {
  $processes = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
  if ($processes.Count -ne 1 -or $processes[0].SessionId -ne (Get-Process -Id $PID).SessionId) {
    throw 'Open only the disposable classic Outlook profile in this Windows session before testing.'
  }

  # The public Connect-Outlook cmdlet can start Outlook. Bind only to an
  # already running instance via the pinned Substrate manager instead.
  $manager = [AdNoctem.Substrate.Interop.OutlookManager]::new()
  return $manager.Connect($false, [Threading.CancellationToken]::None)
}

function Connect-OutlookLabSession {
  param (
    [hashtable]
    $Lab
  )

  $session = Get-RunningLabOutlook
  if ($null -eq $session) {
    throw 'No running Outlook session was available.'
  }
  try {
    Assert-OutlookLabSession -Lab $Lab -Namespace $session.Namespace
    return $session
  }
  catch {
    $session.Dispose()
    throw
  }
}

function Get-OutlookLabFile {
  param (
    [hashtable]
    $Lab,

    [Parameter(Mandatory = $true)]
    [ValidateSet('scratch.pst', 'copy.pst', 'move.pst', 'dated.pst')]
    [string]
    $Name,

    [switch]
    $Existing
  )

  $directory = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Lab.Config.DefaultPstPath), "run-$($Lab.RunId)")
  if ($Lab.RunId -notmatch '\A[0-9a-f]{32}\z' -or $Lab.Directory -ne $directory) {
    throw 'Unexpected Outlook lab run directory.'
  }
  Assert-OutlookLabPath -Path $directory -Directory
  $path = [IO.Path]::Combine($directory, $Name)
  if ($Existing) {
    Assert-OutlookLabPath -Path $path
  }
  elseif (Test-Path -LiteralPath $path -ErrorAction Stop) {
    throw 'Refusing to reuse a lab PST.'
  }
  return $path
}

function Get-OutlookLabAttachment {
  param (
    [object]
    $Root,

    [string]
    $Path
  )

  $entry = @{
    Id   = $Root.StoreID
    Path = $Path
  }
  if ($entry.Id -isnot [string] -or $entry.Id -notmatch '\A(?:[0-9A-F]{2}){16,}\z') {
    throw 'Missing or invalid attachment StoreID.'
  }
  $store = $Root.Store
  try {
    Assert-OutlookLabStore -Store $store -Expected $entry
  }
  finally {
    Remove-ComObject $store
  }
  return $entry
}

function Disconnect-OutlookLabStore {
  param (
    [hashtable]
    $Lab,

    [object]
    $Namespace,

    [object]
    $Root
  )

  # Never detach a store by name or after a failed identity check.
  $owned = $Lab.Scratch
  if (-not $owned -or $Root.StoreID -ne $owned.Id -or $owned.Id -eq $Lab.Config.DefaultStoreId) {
    throw 'Refusing to detach an unverified store.'
  }
  Assert-OutlookLabSession -Lab $Lab -Namespace $Namespace
  $null = Get-OutlookLabAttachment -Root $Root -Path $owned.Path
  $Namespace.RemoveStore($Root)
}

function Initialize-OutlookLabRun {
  param (
    [hashtable]
    $Lab
  )

  $Lab.Session = Connect-OutlookLabSession -Lab $Lab
  $namespace = $Lab.Session.Namespace
  $Lab.RunId = [guid]::NewGuid().ToString('N')
  $directory = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Lab.Config.DefaultPstPath), "run-$($Lab.RunId)")
  $Lab.Directory = (New-Item -Path $directory -ItemType Directory -ErrorAction Stop).FullName
  $path = Get-OutlookLabFile -Lab $Lab -Name 'scratch.pst'
  Assert-OutlookLabSession -Lab $Lab -Namespace $namespace
  $Lab.Root = Add-OutlookStoreRoot -Namespace $namespace -Path $path -ErrorAction Stop

  # Verify the attachment before even changing its display name. The baseline
  # is pinned on disk, while the new PST gets a new identity on every run.
  $Lab.Scratch = Get-OutlookLabAttachment -Root $Lab.Root -Path $path
  Assert-OutlookLabSession -Lab $Lab -Namespace $namespace
  $Lab.Root.Name = "WinkitTest-$($Lab.RunId)"
  $Lab.Scratch.Name = "WinkitTest-$($Lab.RunId)"
  $null = Get-OutlookLabTarget -Lab $Lab
}

function Get-OutlookLabTarget {
  param (
    [hashtable]
    $Lab
  )

  $path = Get-OutlookLabFile -Lab $Lab -Name 'scratch.pst' -Existing
  if ($Lab.Scratch.Path -ne $path -or $Lab.Root.StoreID -ne $Lab.Scratch.Id -or
    $Lab.Scratch.Name -cne "WinkitTest-$($Lab.RunId)" -or $Lab.Root.Name -cne $Lab.Scratch.Name) {
    throw 'The verified scratch store is no longer available.'
  }
  Assert-OutlookLabSession -Lab $Lab -Namespace $Lab.Session.Namespace
  return $Lab.Scratch.Name
}

function Get-OutlookLabArchiveCount {
  param (
    [hashtable]
    $Lab,

    [Parameter(Mandatory = $true)]
    [ValidateSet('copy.pst', 'move.pst')]
    [string]
    $Name
  )

  $path = Get-OutlookLabFile -Lab $Lab -Name $Name -Existing
  $null = Get-OutlookLabTarget -Lab $Lab
  $namespace = $Lab.Session.Namespace
  $archive = Open-OutlookPstStore -Namespace $namespace -LiteralPath $path -Confirm:$false -ErrorAction Stop
  if (-not $archive.AttachedByCall) {
    throw 'Cannot claim ownership of an already attached archive.'
  }
  $entry = Get-OutlookLabAttachment -Root $archive.Root -Path $path
  if ($entry.Id -ne $archive.StoreId -or $archive.Path -ne $path) {
    throw 'Archive context does not match the reopened PST.'
  }
  Assert-OutlookLabSession -Lab $Lab -Namespace $namespace -Archive $entry
  try {
    Get-TestMailCount -Folder $archive.Root
  }
  finally {
    Assert-OutlookLabSession -Lab $Lab -Namespace $namespace -Archive $entry
    Close-OutlookPstStore -Context $archive -ErrorAction Stop | Out-Null
  }
}
