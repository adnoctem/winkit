#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.4' }

<#
.SYNOPSIS
  Reports Outlook accounts, their delivery stores, and data file headroom.
.DESCRIPTION
  Answers the question that decides whether an account can be removed safely:
  which store does each account deliver new mail into, and what else depends on
  that store. Lists every account in the current Outlook profile with its type,
  address, and delivery store, then every data file with its format, Exchange
  backing, size, and remaining headroom against the configured limit.

  Nothing is created, moved, copied, renamed, attached, or detached, and no
  folder is opened. Only account and store properties are read, so this runs on
  Outlook 2007 against Exchange and OST stores, where standard-folder discovery
  is unavailable and Show-OutlookState.ps1 cannot survey the store.

  Findings name the configurations that make removal destructive. The one that
  matters most is an account that delivers into a store it does not own: a POP
  or IMAP account delivering into an Exchange mailbox keeps its only copy of
  that mail inside the OST, and removing the Exchange account discards it.

  Store classification comes from the owning accounts, not the file extension.
  An Outlook 2007 IMAP account is backed by a PST that reports olNotExchange,
  so extension alone would read it as an ordinary local data file while its
  items can still be header-only stubs waiting on the server.

  Before Outlook 2013, an IMAP account saves sent mail and drafts into the
  profile's delivery store instead of the server's folders. That is reported,
  because it means a shared mailbox's sent mail is scattered across the
  workstations that carry it and is not archived with the server-side folders.

  A JSON report is written only when ReportPath or ReportDirectory is supplied.
  Collect those reports across a fleet to plan removals from one place.

  IncludeProfileEvidence adds the MAPI profile tree from the user's registry to
  the inventory. Outlook 2007 cannot report an account's delivery store, but its
  profile records it as "Delivery Store EntryID"; the evidence lists that value
  for each account with the data file it matches. Only an allowlist of value
  names and entry-ID-sized binaries are emitted; everything else appears as a
  name and length, and credential-looking names are withheld entirely.
.PARAMETER ReportDirectory
  Directory for a generated JSON report filename. Created when absent.
.PARAMETER ReportPath
  Exact JSON report path. Refused when the file already exists.
.PARAMETER IncludeProfileEvidence
  Add the redacted MAPI profile tree and each account's recorded delivery store
  entry ID, matched against the profile's data files, to the inventory and report.
.PARAMETER IgnoreAdministrator
  Permit execution from an elevated session. Outlook must run as the same
  Windows user at the same elevation. This override does not switch users or
  profiles.
.PARAMETER PassThru
  Emit the inventory as an object in addition to printing it.
.EXAMPLE
  PS> .\Show-OutlookAccount.ps1
.EXAMPLE
  PS> .\Show-OutlookAccount.ps1 -ReportDirectory 'C:\Managed\Reports'
.EXAMPLE
  PS> .\Show-OutlookAccount.ps1 -IncludeProfileEvidence -ReportDirectory 'C:\Managed\Reports'
  Add the profile's recorded delivery stores, which Outlook 2007 cannot report itself.
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core: not applicable - Outlook is a desktop client.
  SYSTEM-account execution: not applicable - requires an interactive Outlook profile.
  Outlook version: 2007 or later, including Exchange and OST profiles.
  Bitness: Outlook COM automation supports cross-architecture PowerShell clients.
#>

[CmdletBinding()]
[OutputType([PSCustomObject])]
param (
  [string]
  $ReportDirectory,

  [ValidateNotNullOrEmpty()]
  [string]
  $ReportPath,

  [switch]
  $IncludeProfileEvidence,

  [switch]
  $IgnoreAdministrator,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force

# Outlook automation must use the mailbox user's interactive security context.
$_outlookUser = Get-UserInfo
if ($_outlookUser.IsAdministrator) {
  if (-not $IgnoreAdministrator) {
    throw "PowerShell is elevated as '$($_outlookUser.UserName)'. Run this script from a non-elevated PowerShell window as the Windows user who runs Outlook. Use -IgnoreAdministrator only when Outlook intentionally runs elevated under that same user."
  }

  Write-Warning "IgnoreAdministrator permits elevated execution as '$($_outlookUser.UserName)'. Outlook must run under the same Windows user and elevation. This override does not switch users or profiles."
}

# -----------------------------------------------------------------------------

# Outlook 2007 Unicode defaults, in megabytes. Both are overridable per user
# and by policy, so the configured values are read before these are used.
$_defaultMaximumFileSizeMb = 20480
$_defaultWarningFileSizeMb = 19456

# Outlook 15 (2013) is the first release that stores IMAP sent mail and drafts
# in the server's folders instead of the local delivery store.
$_serverSentItemsMajor = 15

# Outlook 14 (2010) is the first release whose object model exposes
# Account.DeliveryStore. Below it the per-account delivery store cannot be read
# at all, so an unresolved delivery reports a limit of the client rather than a
# misconfigured profile.
$_deliveryStoreMajor = 14

$_startedAt = Get-Date

if ($PSBoundParameters.ContainsKey('ReportPath') -and $PSBoundParameters.ContainsKey('ReportDirectory')) {
  throw 'Use ReportPath or ReportDirectory, not both.'
}

$_reportPath = $null

# Reserve the report before opening Outlook so an unwritable destination stops
# the inventory early. No report is written unless one was explicitly requested.
if ($PSBoundParameters.ContainsKey('ReportPath')) {
  if ([string]::IsNullOrWhiteSpace($ReportPath)) {
    throw 'ReportPath must specify a report filename.'
  }

  $_reportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ReportPath)
  $_reportDirectory = Split-Path -Path $_reportPath -Parent
}
elseif ($PSBoundParameters.ContainsKey('ReportDirectory')) {
  if ([string]::IsNullOrWhiteSpace($ReportDirectory)) {
    throw 'ReportDirectory must specify a directory.'
  }

  $_reportDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ReportDirectory)
  $_reportName = 'Show-OutlookAccount-{0}-{1}.json' -f $_startedAt.ToString('yyyyMMdd-HHmmss-fff'), [guid]::NewGuid().ToString('N')
  $_reportPath = Join-Path $_reportDirectory $_reportName
}

if ($_reportPath) {
  if (Test-Path -LiteralPath $_reportPath) {
    throw "Report path already exists: $_reportPath. Choose a new report filename."
  }

  $null = [IO.Directory]::CreateDirectory($_reportDirectory)
}

# -----------------------------------------------------------------------------

function Format-OutlookAccountSize {
  param (
    [Nullable[long]]
    $Bytes
  )

  if ($null -eq $Bytes) {
    return 'unknown'
  }

  if ($Bytes -ge 1GB) {
    return '{0:N1} GB' -f ($Bytes / 1GB)
  }

  if ($Bytes -ge 1MB) {
    return '{0:N1} MB' -f ($Bytes / 1MB)
  }

  return '{0:N0} KB' -f ($Bytes / 1KB)
}

function Get-OutlookAccountFileLimit {
  param (
    [string]
    $OutlookVersion
  )

  # Policy wins over the per-user preference; both are megabyte DWORDs. An
  # unreadable key leaves the documented default in place rather than failing.
  $_maximum = $_defaultMaximumFileSizeMb
  $_warning = $_defaultWarningFileSizeMb
  $_source = 'Default'

  $_paths = @(
    "HKCU:\Software\Microsoft\Office\$OutlookVersion\Outlook\PST",
    "HKCU:\Software\Policies\Microsoft\Office\$OutlookVersion\Outlook\PST"
  )

  foreach ($_path in $_paths) {
    $_configuredMaximum = Get-RegistryValue -Path $_path -Name 'MaxLargeFileSize' -ErrorAction SilentlyContinue
    $_configuredWarning = Get-RegistryValue -Path $_path -Name 'WarnLargeFileSize' -ErrorAction SilentlyContinue

    if ($null -ne $_configuredMaximum) {
      $_maximum = [int]$_configuredMaximum
      $_source = $_path
    }

    if ($null -ne $_configuredWarning) {
      $_warning = [int]$_configuredWarning
      $_source = $_path
    }
  }

  [PSCustomObject]@{
    MaximumMb = $_maximum
    WarningMb = $_warning
    Source    = $_source
  }
}

function Get-OutlookAccountStoreRecord {
  param (
    [object]
    $Store,

    [object]
    $FileLimit
  )

  # The configured limit is a registry fact, not a store property, so headroom
  # is derived here rather than read from the profile.
  $_headroomMb = $null
  $_overWarning = $false
  if ($null -ne $Store.SizeBytes) {
    $_headroomMb = [int]($FileLimit.MaximumMb - ($Store.SizeBytes / 1MB))
    $_overWarning = ($Store.SizeBytes / 1MB) -ge $FileLimit.WarningMb
  }

  [PSCustomObject]@{
    DisplayName               = [string]$Store.DisplayName
    StoreID                   = [string]$Store.StoreID
    FilePath                  = [string]$Store.FilePath
    DataFileFormat            = [string]$Store.DataFileFormat
    ExchangeStoreType         = [int]$Store.ExchangeStoreType
    ExchangeStoreName         = [string]$Store.ExchangeStoreName
    IsExchangeBacked          = [bool]$Store.IsExchangeBacked
    IsSynchronized            = [bool]$Store.IsSynchronized
    MayContainHeaderOnlyItems = [bool]$Store.MayContainHeaderOnlyItems
    SizeBytes                 = $Store.SizeBytes
    HeadroomMb                = $_headroomMb
    ExceedsWarning            = $_overWarning
    DeliveredFrom             = @($Store.DeliveredFrom)
    Evidence                  = [string]$Store.Evidence
  }
}

# -----------------------------------------------------------------------------
# Profile evidence. The account keys hold POP3/IMAP password blobs next to the
# delivery settings, so values are emitted only by allowlist or entry-ID length.

function Get-OutlookAccountProfileValueRule {
  param (
    [string]
    $Name
  )

  $_allowedNames = @(
    'Account Name',
    'Display Name',
    'Email',
    'Delivery Store EntryID',
    'Delivery Folder EntryID',
    'Mini UID',
    'clsid',
    'Service Name',
    'Service UID',
    'PR_PROFILE_HOME_SERVER',
    'Next Account ID',
    'Account Order',
    'Default Store EntryID',
    'PST Path',
    'PST Config'
  )

  # A name matching this is never emitted, not even as a length.
  $_forbiddenPattern = 'pass|pwd|password|cred|secret|token|salt|key$|hash|auth|signature|cert|pfx|private'

  [PSCustomObject]@{
    Forbidden = -not [string]::IsNullOrEmpty($Name) -and $Name -match $_forbiddenPattern
    Allowed   = $_allowedNames -contains $Name
  }
}

function ConvertTo-OutlookAccountHex {
  param (
    [byte[]]
    $Bytes
  )

  if ($null -eq $Bytes -or $Bytes.Length -eq 0) {
    return ''
  }

  return [BitConverter]::ToString($Bytes).Replace('-', '').ToLowerInvariant()
}

function Read-OutlookAccountProfileKey {
  param (
    [Microsoft.Win32.RegistryKey]
    $Key,

    [string]
    $Path,

    [int]
    $Depth
  )

  # Binary values in this length range are candidate entry IDs and are emitted as hex even when the name is unknown.
  $_entryIdMinimum = 16
  $_entryIdMaximum = 512

  $_values = New-Object System.Collections.ArrayList
  foreach ($_name in $Key.GetValueNames()) {
    $_label = $_name
    if ([string]::IsNullOrEmpty($_label)) {
      $_label = '(default)'
    }

    $_kind = $Key.GetValueKind($_name).ToString()
    $_rule = Get-OutlookAccountProfileValueRule -Name $_label
    if ($_rule.Forbidden) {
      $null = $_values.Add([PSCustomObject]@{
          Name    = $_label
          Kind    = $_kind
          Length  = $null
          Emitted = $false
          Reason  = 'Name matches the credential pattern.'
          Hex     = $null
          Text    = $null
        })
      continue
    }

    $_raw = $Key.GetValue($_name, $null, 'DoNotExpandEnvironmentNames')
    $_bytes = $null
    $_length = $null
    if ($_raw -is [byte[]]) {
      $_bytes = [byte[]]$_raw
      $_length = $_bytes.Length
    }
    elseif ($_raw -is [string]) {
      $_length = $_raw.Length
    }

    $_candidate = -not $_rule.Allowed -and $null -ne $_bytes -and
    $_bytes.Length -ge $_entryIdMinimum -and $_bytes.Length -le $_entryIdMaximum
    if (-not $_rule.Allowed -and -not $_candidate) {
      $null = $_values.Add([PSCustomObject]@{
          Name    = $_label
          Kind    = $_kind
          Length  = $_length
          Emitted = $false
          Reason  = 'Not in the allowlist and not a candidate entry ID.'
          Hex     = $null
          Text    = $null
        })
      continue
    }

    # Text is decoded only for allowlisted names that are not identifiers; profile strings are Unicode REG_BINARY.
    $_hex = $null
    $_text = $null
    if ($null -ne $_bytes) {
      $_hex = ConvertTo-OutlookAccountHex -Bytes $_bytes
      if ($_rule.Allowed -and $_label -notmatch 'EntryID|UID|clsid') {
        $_text = [Text.Encoding]::Unicode.GetString($_bytes).Trim([char]0)
      }
    }
    elseif ($_rule.Allowed -and $_raw -is [string]) {
      $_text = [string]$_raw
    }

    $_reason = 'Allowlisted name.'
    if (-not $_rule.Allowed) {
      $_reason = 'Candidate entry ID by length.'
    }

    $null = $_values.Add([PSCustomObject]@{
        Name    = $_label
        Kind    = $_kind
        Length  = $_length
        Emitted = $true
        Reason  = $_reason
        Hex     = $_hex
        Text    = $_text
      })
  }

  $_children = New-Object System.Collections.ArrayList
  if ($Depth -gt 0) {
    foreach ($_childName in $Key.GetSubKeyNames()) {
      $_child = $null
      try {
        $_child = $Key.OpenSubKey($_childName)
      }
      catch {
        $null = $_children.Add([PSCustomObject]@{
            Path  = "$Path\$_childName"
            Error = $_.Exception.Message
          })
        continue
      }

      if ($null -eq $_child) {
        continue
      }

      try {
        $null = $_children.Add((Read-OutlookAccountProfileKey -Key $_child -Path "$Path\$_childName" -Depth ($Depth - 1)))
      }
      finally {
        $_child.Close()
      }
    }
  }

  [PSCustomObject]@{
    Path     = $Path
    Values   = @($_values.ToArray())
    Children = @($_children.ToArray())
  }
}

function Get-OutlookAccountProfileEvidence {
  param (
    [object[]]
    $Store = @(),

    [string]
    $RegistryRoot = 'Software'
  )

  $_officeVersions = @('12.0', '14.0', '15.0', '16.0')

  # Outlook 2013 moved the profiles below the Office version key, so both locations are read.
  $_searchRoots = @("$RegistryRoot\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles")
  foreach ($_version in $_officeVersions) {
    $_searchRoots += "$RegistryRoot\Microsoft\Office\$_version\Outlook\Profiles"
  }

  $_defaultProfiles = New-Object System.Collections.ArrayList
  foreach ($_version in $_officeVersions) {
    $_outlookKey = "HKCU:\$RegistryRoot\Microsoft\Office\$_version\Outlook"
    if (Test-Path -LiteralPath $_outlookKey) {
      $_properties = Get-ItemProperty -LiteralPath $_outlookKey -ErrorAction SilentlyContinue
      $null = $_defaultProfiles.Add([PSCustomObject]@{
          OfficeVersion  = $_version
          DefaultProfile = $_properties.DefaultProfile
        })
    }
  }

  $_profiles = New-Object System.Collections.ArrayList
  foreach ($_searchRoot in $_searchRoots) {
    if (-not (Test-Path -LiteralPath "HKCU:\$_searchRoot")) {
      continue
    }

    foreach ($_profileKey in @(Get-ChildItem -LiteralPath "HKCU:\$_searchRoot" -ErrorAction SilentlyContinue)) {
      $_relative = "$_searchRoot\$($_profileKey.PSChildName)"
      $_record = [PSCustomObject]@{
        ProfileName = $_profileKey.PSChildName
        Root        = $_searchRoot
        Error       = $null
        Tree        = $null
      }

      $_opened = $null
      try {
        $_opened = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($_relative)
        if ($null -eq $_opened) {
          $_record.Error = "OpenSubKey returned null for '$_relative'."
        }
        else {
          $_record.Tree = Read-OutlookAccountProfileKey -Key $_opened -Path $_profileKey.PSChildName -Depth 3
        }
      }
      catch {
        $_record.Error = $_.Exception.Message
      }
      finally {
        if ($null -ne $_opened) {
          $_opened.Close()
        }
      }

      $null = $_profiles.Add($_record)
    }
  }

  # Each account key that records a delivery store, matched to the data file with the same entry ID.
  $_deliveryStores = New-Object System.Collections.ArrayList
  $_pending = New-Object System.Collections.Queue
  foreach ($_profile in $_profiles) {
    if ($null -ne $_profile.Tree) {
      $_pending.Enqueue([PSCustomObject]@{
          Profile = $_profile.ProfileName
          Node    = $_profile.Tree
        })
    }
  }

  while ($_pending.Count -gt 0) {
    $_entry = $_pending.Dequeue()
    $_delivery = @($_entry.Node.Values | Where-Object { $_.Name -eq 'Delivery Store EntryID' -and $_.Hex })
    if ($_delivery.Count -gt 0) {
      $_accountName = @($_entry.Node.Values | Where-Object { $_.Name -eq 'Account Name' } | ForEach-Object { $_.Text }) | Select-Object -First 1
      $_entryId = $_delivery[0].Hex
      $_matches = @($Store | Where-Object { ([string]$_.StoreID).Equals($_entryId, [StringComparison]::OrdinalIgnoreCase) })
      $_matchedStore = $null
      $_matchedPath = $null
      if ($_matches.Count -eq 1) {
        $_matchedStore = $_matches[0].DisplayName
        $_matchedPath = $_matches[0].FilePath
      }

      $null = $_deliveryStores.Add([PSCustomObject]@{
          ProfileName          = $_entry.Profile
          AccountKey           = $_entry.Node.Path
          AccountName          = $_accountName
          DeliveryStoreEntryID = $_entryId
          MatchedStore         = $_matchedStore
          MatchedFilePath      = $_matchedPath
        })
    }

    foreach ($_child in @($_entry.Node.Children)) {
      if ($null -ne $_child.Values) {
        $_pending.Enqueue([PSCustomObject]@{
            Profile = $_entry.Profile
            Node    = $_child
          })
      }
    }
  }

  [PSCustomObject]@{
    DefaultProfiles = @($_defaultProfiles.ToArray())
    Profiles        = @($_profiles.ToArray())
    DeliveryStores  = @($_deliveryStores.ToArray())
  }
}

# -----------------------------------------------------------------------------

$_context = $null
$_accounts = @()
$_stores = @()
$_findings = New-Object System.Collections.ArrayList
$_outlookVersion = $null
$_outlookMajor = 0
$_fileLimit = $null

try {
  Write-Log -Message 'Connecting to Outlook and reading the profile...' -Color Cyan
  $_context = Connect-Outlook

  $_outlookVersion = [string]$_context.App.Version
  $_outlookMajor = [int](($_outlookVersion -split '\.')[0])
  if ($_outlookMajor -lt 12) {
    throw "Outlook 2007 (version 12) or later is required. Detected Outlook version: $_outlookVersion"
  }

  $_fileLimit = Get-OutlookAccountFileLimit -OutlookVersion "$_outlookMajor.0"

  # One correlated read of accounts and stores. Neither command opens a folder,
  # so this completes where standard-folder discovery is unavailable.
  $_accounts = @(Get-OutlookAccount -Namespace $_context.Namespace)
  $_stores = @(Get-OutlookStore -Namespace $_context.Namespace | ForEach-Object { Get-OutlookAccountStoreRecord -Store $_ -FileLimit $_fileLimit })
}
finally {
  if ($_context) {
    Remove-ComObject $_context.Namespace $_context.App
  }

  Invoke-ComGarbageCollection
}

# The profile records each account's delivery store even where Outlook cannot report it. Read only on request.
$_profileEvidence = $null
if ($IncludeProfileEvidence) {
  $_profileEvidence = Get-OutlookAccountProfileEvidence -Store $_stores
}

# -----------------------------------------------------------------------------

function Add-OutlookAccountFinding {
  param (
    [string]
    $Severity,

    [string]
    $Code,

    [string]
    $Subject,

    [string]
    $Detail
  )

  $null = $_findings.Add([PSCustomObject]@{
      Severity = $Severity
      Code     = $Code
      Subject  = $Subject
      Detail   = $Detail
    })
}

# An Exchange-backed store in the profile is what makes an unresolved delivery
# dangerous rather than merely untidy: the store that could not be named may be
# the OST, and removing the Exchange account would take that mail with it.
$_hasExchangeBackedStore = @($_stores | Where-Object { $_.IsExchangeBacked }).Count -gt 0

# Stated once so the reports distinguish a profile that cannot be read from one
# that is configured wrongly. The two call for different work.
$_unresolvedCause = 'The delivery store did not resolve.'

if ($_outlookMajor -lt $_deliveryStoreMajor) {
  $_unresolvedCause = "Outlook $_outlookVersion does not expose a per-account delivery store; Outlook 2010 is the first version that does."
}

# Why a delivery store had to be taken from the profile rather than read from
# the account. Below Outlook 2010 that is the client; above it, the account.
$_inferenceCause = 'This account reported no delivery store of its own.'

if ($_outlookMajor -lt $_deliveryStoreMajor) {
  $_inferenceCause = "Outlook $_outlookVersion does not expose a per-account delivery store; Outlook 2010 is the first version that does."
}

foreach ($_account in $_accounts) {
  $_target = @()

  if ($_account.DeliveryStoreID) {
    $_target = @($_stores | Where-Object { $_.StoreID -eq $_account.DeliveryStoreID })
  }

  # How the delivery store was established decides what the value is worth. A
  # module that predates the field only ever reported one read from the account.
  $_inferred = $false

  if ($_account.PSObject.Properties['IsDeliveryStoreInferred']) {
    $_inferred = [bool]$_account.IsDeliveryStoreInferred
  }

  # Reported ahead of the delivery findings because it depends only on the
  # account type and the client version. On a client that cannot name the
  # delivery store this is still the record of which workstation holds the
  # mailbox's local sent mail, and that record disappears on upgrade.
  if ($_account.AccountTypeName -eq 'IMAP' -and $_outlookMajor -lt $_serverSentItemsMajor) {
    $_sentItemsStore = 'the local delivery store'

    if ($_target.Count -eq 1 -and $_inferred) {
      $_sentItemsStore = "the profile's default delivery store '$($_target[0].DisplayName)'"
    }
    elseif ($_target.Count -eq 1) {
      $_sentItemsStore = "the local delivery store '$($_target[0].DisplayName)'"
    }

    Add-OutlookAccountFinding -Severity 'Warning' -Code 'LocalImapSentItems' -Subject $_account.DisplayName -Detail "Outlook $_outlookVersion saves this IMAP account's sent mail and drafts into $_sentItemsStore, not into the server's folders. Collect Sent Items and Drafts from this workstation before the mailbox counts as archived."
  }

  # Fail closed. An unresolved delivery store cannot be shown to be safe, so on
  # a profile holding an Exchange-backed store it is reported as critical and
  # the report stops being an exit gate. Exchange mail belongs in the mailbox
  # regardless, so only the other account types are at risk.
  $_unresolvedSeverity = 'Warning'

  if ($_hasExchangeBackedStore -and $_account.AccountType -ne 0) {
    $_unresolvedSeverity = 'Critical'
  }

  if (-not $_account.DeliveryStoreID) {
    $_detail = 'No delivery store resolved. Confirm the delivery location in Account Settings before changing this profile.'

    if ($_unresolvedSeverity -eq 'Critical') {
      $_detail = "$_unresolvedCause This profile holds an Exchange-backed store, so this $($_account.AccountTypeName) account may deliver into it. Read the delivery location in Account Settings, re-point it to a PST, and treat this account as unresolved rather than clear until a client that can report it confirms the change."
    }

    Add-OutlookAccountFinding -Severity $_unresolvedSeverity -Code 'NoDeliveryStore' -Subject $_account.DisplayName -Detail $_detail

    continue
  }

  if ($_target.Count -ne 1) {
    $_detail = "Delivery store '$($_account.DeliveryStoreName)' is not among the profile data files."

    if ($_unresolvedSeverity -eq 'Critical') {
      $_detail = "$_detail This profile holds an Exchange-backed store, so it cannot be ruled out as the destination. Confirm the delivery location in Account Settings before removing any account."
    }

    Add-OutlookAccountFinding -Severity $_unresolvedSeverity -Code 'UnknownDeliveryStore' -Subject $_account.DisplayName -Detail $_detail

    continue
  }

  # Named, but not read from the account. The profile default is where new mail
  # lands unless this account was re-pointed, and a client that cannot report
  # delivery cannot report the override either. That makes the destination a
  # reading to confirm rather than an unknown, but not a reading taken here.
  if ($_inferred) {
    Add-OutlookAccountFinding -Severity 'Warning' -Code 'InferredDeliveryStore' -Subject $_account.DisplayName -Detail "$_inferenceCause Delivery is reported from the profile's default store '$($_target[0].DisplayName)', which is where new mail lands unless this account was re-pointed. Confirm it against the delivery location shown on the account's entry in Account Settings before removing any account or data file."
  }

  # The configuration that makes account removal destructive: an account whose
  # mail lands in a store belonging to a different account.
  if ($_account.AccountType -ne 0 -and $_target[0].IsExchangeBacked) {
    $_detail = "$($_account.AccountTypeName) mail is delivered into the Exchange-backed store '$($_target[0].DisplayName)'. Removing the Exchange account discards this account's mail with the OST. Re-point delivery to a PST first."

    if ($_inferred) {
      $_detail = "$($_account.AccountTypeName) mail is delivered into the Exchange-backed store '$($_target[0].DisplayName)' by the profile default, and Outlook $_outlookVersion cannot report a per-account override. Removing the Exchange account discards this account's mail with the OST. Confirm the delivery location in Account Settings, then re-point delivery to a PST."
    }

    Add-OutlookAccountFinding -Severity 'Critical' -Code 'DeliversIntoExchange' -Subject $_account.DisplayName -Detail $_detail
  }
}

foreach ($_store in $_stores) {
  if ($_store.DataFileFormat -eq 'OST') {
    Add-OutlookAccountFinding -Severity 'Information' -Code 'SynchronizedStore' -Subject $_store.DisplayName -Detail 'OST contents are not recoverable from the file alone. Archive through a connected profile, not by copying the file.'
  }
  elseif ($_store.IsSynchronized) {
    Add-OutlookAccountFinding -Severity 'Information' -Code 'SynchronizedStore' -Subject $_store.DisplayName -Detail "This data file mirrors server state. $($_store.Evidence) Removing mail from it can remove the server copy and reach every other client."
  }

  # Names the stores where an archive must verify each message body first.
  if ($_store.MayContainHeaderOnlyItems) {
    Add-OutlookAccountFinding -Severity 'Information' -Code 'HeaderOnlyItems' -Subject $_store.DisplayName -Detail 'Items here can be header-only stubs. Archiving verifies each message is fully downloaded and stops rather than moving a stub; download full items in Outlook first.'
  }

  if ($_store.ExceedsWarning) {
    Add-OutlookAccountFinding -Severity 'Critical' -Code 'FileSizeLimit' -Subject $_store.DisplayName -Detail "$(Format-OutlookAccountSize -Bytes $_store.SizeBytes) of a $($_fileLimit.MaximumMb) MB limit, $($_store.HeadroomMb) MB remaining. Outlook stops delivering into this file when the limit is reached."
  }
}

# -----------------------------------------------------------------------------

Write-Log -Message "`nOutlook $_outlookVersion | data file limit: $($_fileLimit.MaximumMb) MB (warn at $($_fileLimit.WarningMb) MB, source: $($_fileLimit.Source))" -Color Cyan

Write-Log -Message "`nAccounts: $(@($_accounts).Count)" -Color Cyan
Write-Log -Message ('  {0,-38} {1,-9} {2}' -f 'Account', 'Type', 'Delivers into') -Color Gray
foreach ($_account in $_accounts) {
  $_deliveryLabel = $_account.DeliveryStoreName
  if (-not $_deliveryLabel) {
    $_deliveryLabel = '(none resolved)'
  }

  Write-Log -Message ('  {0,-38} {1,-9} {2}' -f $_account.DisplayName, $_account.AccountTypeName, $_deliveryLabel) -Color Gray
}

Write-Log -Message "`nData files: $(@($_stores).Count)" -Color Cyan
Write-Log -Message ('  {0,-32} {1,-7} {2,-18} {3,-10} {4}' -f 'Store', 'Format', 'Exchange', 'Size', 'Path') -Color Gray
foreach ($_store in $_stores) {
  Write-Log -Message ('  {0,-32} {1,-7} {2,-18} {3,-10} {4}' -f $_store.DisplayName, $_store.DataFileFormat, $_store.ExchangeStoreName, (Format-OutlookAccountSize -Bytes $_store.SizeBytes), $_store.FilePath) -Color Gray

  if (@($_store.DeliveredFrom).Count -gt 0) {
    Write-Log -Message ('      receives delivery from: {0}' -f (@($_store.DeliveredFrom) -join ', ')) -Color Gray
  }
}

if ($null -ne $_profileEvidence) {
  Write-Log -Message "`nProfile evidence: $(@($_profileEvidence.Profiles).Count) profile(s), $(@($_profileEvidence.DeliveryStores).Count) recorded delivery store(s)" -Color Cyan
  foreach ($_recorded in $_profileEvidence.DeliveryStores) {
    $_storeLabel = '(no matching data file)'
    if ($_recorded.MatchedStore) {
      $_storeLabel = "$($_recorded.MatchedStore) ($($_recorded.MatchedFilePath))"
    }

    Write-Log -Message ('  {0,-38} records delivery into {1}' -f $_recorded.AccountName, $_storeLabel) -Color Gray
  }
}

$_critical = @($_findings | Where-Object { $_.Severity -eq 'Critical' })
$_warnings = @($_findings | Where-Object { $_.Severity -eq 'Warning' })

if (@($_findings).Count -eq 0) {
  Write-Log -Message "`nFindings: none" -Color Green
}
else {
  $_findingColor = 'Yellow'
  if (@($_critical).Count -gt 0) {
    $_findingColor = 'Red'
  }

  Write-Log -Message "`nFindings: $(@($_critical).Count) critical, $(@($_warnings).Count) warning, $(@($_findings).Count - @($_critical).Count - @($_warnings).Count) informational" -Color $_findingColor
  foreach ($_finding in $_findings) {
    Write-Log -Message ('  [{0}] {1}: {2}' -f $_finding.Severity, $_finding.Subject, $_finding.Detail) -Color Gray
  }
}

if (@($_critical).Count -gt 0) {
  Write-Warning 'This profile has a configuration where removing an account destroys another account''s mail. Resolve the critical findings before changing accounts or data files.'
}

$_inventory = [PSCustomObject]@{
  SchemaVersion   = 2
  Script          = 'Show-OutlookAccount'
  StartedAt       = $_startedAt.ToString('o')
  FinishedAt      = (Get-Date).ToString('o')
  ComputerName    = $env:COMPUTERNAME
  UserName        = $_outlookUser.UserName
  OutlookVersion  = $_outlookVersion
  FileLimit       = $_fileLimit
  Accounts        = @($_accounts)
  Stores          = @($_stores)
  Findings        = @($_findings)
  CriticalCount   = @($_critical).Count
  ProfileEvidence = $_profileEvidence
  ReportPath      = $_reportPath
}

if ($_reportPath) {
  try {
    $_json = $_inventory | ConvertTo-FormattedJson -Depth 20
    $_encoding = New-Object Text.UTF8Encoding($true)
    # The destination may have appeared during a long survey.
    $_stream = [IO.File]::Open($_reportPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
      $_preamble = $_encoding.GetPreamble()
      $_stream.Write($_preamble, 0, $_preamble.Length)
      $_bytes = $_encoding.GetBytes($_json)
      $_stream.Write($_bytes, 0, $_bytes.Length)
    }
    finally {
      $_stream.Dispose()
    }
    Write-Log -Message "`nJSON report: $_reportPath" -Color Cyan
  }
  catch {
    $_inventory.ReportPath = $null
    Write-Warning "JSON report could not be written: $($_.Exception.Message)"
  }
}

$_inventoryResult = New-OperationResult -Target 'Outlook' -Source 'Outlook' -Action 'Inventory' -Status 'Completed' -Detail ('{0} account(s), {1} data file(s), {2} critical finding(s)' -f @($_accounts).Count, @($_stores).Count, @($_critical).Count)
$_operationLog = Write-OperationResultLog -Results @($_inventoryResult) -ScriptName 'Show-OutlookAccount' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru) {
  $_inventory
}
