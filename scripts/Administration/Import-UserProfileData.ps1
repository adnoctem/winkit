#Requires -Version 5.1
#Requires -RunAsAdministrator
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.4' }

<#
.SYNOPSIS
  Imports staged user data into an existing, signed-out Windows profile.
.DESCRIPTION
  Copies ordinary data folders from an extracted backup using robocopy, checks every
  included file with SHA-256, and applies the target profile's inherited permissions
  and user ownership to the selected destination trees. Existing custom permissions
  within those trees are reset, including on destination-only files. Other profile
  folders and the profile registry are not changed.

  Resolve the target account by name or SID. It must already have a local, unloaded
  profile. Source and destination must be separate local NTFS directories. Keep the
  user signed out and the staging data unchanged for the entire run.

  ABB export/download and extraction are preparation steps. This script does not
  contact Synology or restore a disk image. AppData, profile hives, PSTs, OSTs,
  desktop.ini and Thumbs.db are excluded. Source junctions and symbolic links are
  skipped; destination reparse points, encrypted files, and offline/cloud
  placeholders stop the run.

  Before hashing, planned destination paths are checked with robocopy /L. A
  directory path longer than 247 characters or a file path longer than 259
  characters stops the run with a list; shorten the target path or map the data
  elsewhere. The public desktop and folders outside the profile are not included;
  use Show-UserDataInventory.ps1 to plan those and import its folder-map.json with
  -FolderMapPath, or map selected extra locations with -FolderMap.

  The default folders are Desktop, Documents, Downloads, Pictures, Music, Videos,
  Favorites, Contacts, Links, Saved Games, and Searches. Missing default folders are
  reported and skipped. Explicitly selected or mapped source folders must exist.
  Paths are literal on-disk names, not localized Explorer display names.
.PARAMETER SourcePath
  Extracted old profile directory, for example C:\Migration\User1. Select the
  directory containing Documents and Desktop, not the ZIP file or disk root.
.PARAMETER TargetUser
  Qualified account name (NEWDOMAIN\User1, COMPUTER\User1) or user SID. The user must
  have signed in once to create their profile, then signed out.
.PARAMETER Folder
  Relative data directories to copy to the same relative path in the target profile.
  Replaces the default list. AppData and system/profile directories are not allowed.
.PARAMETER FolderMap
  Additional source-relative to target-relative directory mappings, for example
  @{ 'Business Data' = 'Documents\Business Data' }. Use -Folder @() for mappings only.
  A source inside another selected source is excluded from the outer copy. A
  destination inside another destination is allowed when the outer source has no
  item at that path. Identical sources or destinations are refused.
  Redirected/OneDrive folders are not discovered automatically: specify their actual
  local relative destination explicitly, with sync stopped and files hydrated.
.PARAMETER FolderMapPath
  folder-map.json written by Show-UserDataInventory.ps1. Its mapping sources are
  relative to SourcePath, the staging root holding each extracted download, and its
  targets are relative to the target profile. Replaces -Folder and -FolderMap. Every
  mapped source must exist. The file's notes are shown before the plan.
.PARAMETER Overwrite
  Allow differing files at matching destination paths to be replaced. Without this
  switch, any content conflict fails before copying. Destination-only files remain.
.PARAMETER RemoveSource
  After ALL folders pass copy, content, permission, and audit checks, delete only
  verified included source files and empty selected directories. Excluded files,
  links, unselected folders, and SourcePath itself remain. Staging is retained by default.
.PARAMETER ReportDirectory
  Parent for unique run directories holding manifest.json, operations.jsonl and native
  logs. Defaults to ProgramData\winkit\ProfileImports. Must be outside source and target.
  Each run directory is restricted to the operator, Administrators, and SYSTEM. With
  -DryRun, a preview report is written only when ReportDirectory is given explicitly.
.PARAMETER ReserveBytes
  Free bytes to retain after the conservative full-source-size estimate. Default: 256 MB.
.PARAMETER DryRun
  Validate, hash files, and report the plan without copying or changing ACLs. Writes
  nothing unless -ReportDirectory is given; then manifest.json and operations.jsonl record
  the planned folders, source hashes, and status Preview, or Failed with the reason.
.PARAMETER PassThru
  Return structured results, including the report path and per-folder status.
.EXAMPLE
  PS> .\Import-UserProfileData.ps1 -SourcePath C:\Migration\User1 -TargetUser 'NEWDOMAIN\User1' -DryRun
  Preview the standard data folders for an existing signed-out target user.
.EXAMPLE
  PS> .\Import-UserProfileData.ps1 -SourcePath C:\Migration\User1 -TargetUser 'NEWDOMAIN\User1' -Folder Desktop,Documents,Downloads -PassThru
  Copy the selected data, normalize their permissions, and retain staging.
.EXAMPLE
  PS> .\Import-UserProfileData.ps1 -SourcePath C:\Migration\User1 -TargetUser 'NEWDOMAIN\User1' -Folder @() -FolderMap @{ 'Business Data' = 'Documents\Business Data' } -RemoveSource -PassThru
  Import an explicitly mapped data directory and clean up only verified staged files.
.EXAMPLE
  PS> .\Import-UserProfileData.ps1 -SourcePath C:\Managed\Migration -TargetUser 'NEWDOMAIN\User1' -FolderMapPath C:\Reports\folder-map.json -DryRun
  Preview an import planned by Show-UserDataInventory.ps1 from several extracted downloads.
.LINK
  https://github.com/adnoctem/winkit
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
  Server Core: supported - local filesystem, registry, CIM, and native Windows tools.
  SYSTEM-account execution: supported if the target account resolves and files are accessible.
  Work is not transactional: failed copies or ACL operations may leave partial changes.
  Do not use on a live profile, a writable shared staging tree, or an active sync folder.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string]
  $SourcePath,

  [Parameter(Mandatory = $true)]
  [ValidateNotNullOrEmpty()]
  [string]
  $TargetUser,

  [AllowEmptyCollection()]
  [string[]]
  $Folder = @(
    'Desktop',
    'Documents',
    'Downloads',
    'Pictures',
    'Music',
    'Videos',
    'Favorites',
    'Contacts',
    'Links',
    'Saved Games',
    'Searches'
  ),

  [System.Collections.IDictionary]
  $FolderMap = @{},

  [string]
  $FolderMapPath,

  [switch]
  $Overwrite,

  [switch]
  $RemoveSource,

  [string]
  $ReportDirectory = (Join-Path $env:ProgramData 'winkit\ProfileImports'),

  [ValidateRange(0, [long]::MaxValue)]
  [long]
  $ReserveBytes = 256MB,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.4 -Force

$ErrorActionPreference = 'Stop'
if ($DryRun) {
  # Load the in-box modules this script calls before WhatIf is on. Loading one under WhatIf prints "What if"
  # lines, leaves its aliases undefined, and can break PowerShell 7's proxies for Windows PowerShell modules.
  Import-Module -Name CimCmdlets -ErrorAction SilentlyContinue
  $WhatIfPreference = $true
}

$_preview = [bool]$WhatIfPreference

$_results = New-Object System.Collections.ArrayList
$_plan = New-Object System.Collections.ArrayList
$_warnings = New-Object System.Collections.ArrayList
$_runId = '{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N')
$_runDirectory = $null
$_manifestPath = $null
$_failure = $null
$_status = 'Skipped'
$_source = $null
$_profile = $null
$_startedAt = [DateTime]::UtcNow.ToString('o')
$_actor = [Security.Principal.WindowsIdentity]::GetCurrent().Name

# Path checks use literal local paths and reject every existing reparse ancestor.
function Resolve-ImportPath {
  param (
    [string]
    $Path
  )

  $_resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
  if ($_resolved -notmatch '^[A-Za-z]:\\' -or $_resolved.Substring(2).Contains(':')) {
    throw "Use a local drive path without alternate data streams: $Path"
  }

  $_resolved = [IO.Path]::GetFullPath($_resolved).TrimEnd('\')
  if ($_resolved.Length -le 2) {
    throw 'A drive root cannot be used as an import directory.'
  }

  Assert-ImportPath -Path $_resolved
  return $_resolved
}

function Assert-ImportPath {
  param (
    [string]
    $Path
  )

  $_current = $Path
  while ($_current -and $_current.Length -gt 3) {
    if (Test-Path -LiteralPath $_current) {
      $_item = Get-Item -LiteralPath $_current -Force
      if (($_item.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
        throw "Reparse-point path is not allowed: $_current"
      }
    }

    $_current = Split-Path -Path $_current -Parent
  }
}

function Test-ImportPathWithin {
  param (
    [string]
    $Path,

    [string]
    $Root
  )

  return $Path.Equals($Root, [StringComparison]::OrdinalIgnoreCase) -or
  $Path.StartsWith($Root.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)
}

function Join-ImportDataPath {
  param (
    [string]
    $Root,

    [string]
    $RelativePath
  )

  $_parts = @($RelativePath -split '[\\/]')
  foreach ($_part in $_parts) {
    if ([string]::IsNullOrWhiteSpace($_part) -or $_part -in @('.', '..') -or
      $_part -match '[<>:"|?*]' -or $_part -match '[. ]$' -or
      $_part -match '^(AppData|Application Data|Local Settings|Windows|Program Files( \(x86\))?|ProgramData)$' -or
      $_part -match '^(NTUSER\.|UsrClass\.)') {
      throw "Not a relative user-data directory: '$RelativePath'."
    }
  }

  $_joined = [IO.Path]::GetFullPath((Join-Path $Root ($_parts -join '\')))
  if (-not (Test-ImportPathWithin -Path $_joined -Root $Root) -or $_joined -eq $Root) {
    throw "Data directory escapes its root: $RelativePath"
  }

  return $_joined
}

function Resolve-ImportIdentity {
  param (
    [string]
    $User
  )

  if ($User -match '^S-1-') {
    $_sid = New-Object Security.Principal.SecurityIdentifier($User)
    $null = $_sid.Translate([Security.Principal.NTAccount])
  }
  else {
    $_account = New-Object Security.Principal.NTAccount($User)
    $_sid = $_account.Translate([Security.Principal.SecurityIdentifier])
  }

  return [PSCustomObject]@{
    SID  = $_sid.Value
    User = $_sid.Translate([Security.Principal.NTAccount]).Value
  }
}

function Get-ImportProfile {
  param (
    [string]
    $User
  )

  $_identity = Resolve-ImportIdentity -User $User
  $_profiles = @(Get-CimInstance -ClassName Win32_UserProfile -Filter "SID='$($_identity.SID)'")
  if ($_profiles.Count -ne 1 -or $_profiles[0].Special -or ($_profiles[0].Status -band 9) -ne 0) {
    throw "The target must have one ordinary local profile. Sign in once, then sign out: $User"
  }

  $_profilePath = Resolve-ImportPath -Path $_profiles[0].LocalPath
  $_registryPath = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\{0}' -f $_identity.SID
  $_registered = (Get-ItemProperty -LiteralPath $_registryPath -Name ProfileImagePath).ProfileImagePath
  $_registered = Resolve-ImportPath -Path ([Environment]::ExpandEnvironmentVariables($_registered))
  if ($_registered -ne $_profilePath -or -not (Test-Path -LiteralPath $_profilePath -PathType Container) -or
    -not (Test-Path -LiteralPath (Join-Path $_profilePath 'NTUSER.DAT') -PathType Leaf)) {
    throw 'CIM and ProfileList must identify the same existing profile directory.'
  }

  if ($_profiles[0].Loaded -or
    (Test-Path -LiteralPath "Registry::HKEY_USERS\$($_identity.SID)") -or
    (Test-Path -LiteralPath "Registry::HKEY_USERS\$($_identity.SID)_Classes")) {
    throw "The target profile is loaded. Sign the user out and stop background tasks using it: $User"
  }

  return [PSCustomObject]@{
    SID  = $_identity.SID
    Path = $_profilePath
    User = $_identity.User
  }
}

function Assert-ImportProfileUnchanged {
  param (
    [object]
    $TargetProfile
  )

  $_current = Get-ImportProfile -User $TargetProfile.SID
  if ($_current.Path -ne $TargetProfile.Path -or $_current.SID -ne $TargetProfile.SID) {
    throw 'The target profile changed during the import.'
  }
}

function Get-ImportVolume {
  param (
    [string]
    $Path
  )

  $_drive = New-Object IO.DriveInfo([IO.Path]::GetPathRoot($Path))
  if (-not $_drive.IsReady -or $_drive.DriveType -ne [IO.DriveType]::Fixed -or $_drive.DriveFormat -ne 'NTFS') {
    throw "Import paths must be on ready local fixed NTFS volumes: $Path"
  }

  return $_drive
}

function Get-ImportReparseInfo {
  param (
    [string]
    $Path
  )

  # Windows PowerShell 5.1 reports an empty LinkType and Target for junctions whose ACL denies listing, which is
  # how Windows creates Documents\My Pictures and its siblings. The tag is read from the directory entry and the
  # target with FSCTL_GET_REPARSE_POINT on a handle that only reads attributes, which that deny entry allows.
  if ($null -eq ('WinkitImport.ReparsePoint' -as [type])) {
    Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace WinkitImport
{
    public static class ReparsePoint
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct FindData
        {
            public uint Attributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME Created;
            public System.Runtime.InteropServices.ComTypes.FILETIME Accessed;
            public System.Runtime.InteropServices.ComTypes.FILETIME Written;
            public uint SizeHigh;
            public uint SizeLow;
            public uint Reserved0;
            public uint Reserved1;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string FileName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)]
            public string AlternateName;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr FindFirstFileW(string name, out FindData data);

        [DllImport("kernel32.dll")]
        private static extern bool FindClose(IntPtr handle);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFileW(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool DeviceIoControl(SafeFileHandle handle, uint code, IntPtr input, uint inputSize, byte[] output, uint outputSize, out uint returned, IntPtr overlapped);

        public static uint GetTag(string path)
        {
            FindData data;
            IntPtr handle = FindFirstFileW(path, out data);
            if (handle == new IntPtr(-1))
                throw new Win32Exception(Marshal.GetLastWin32Error());
            FindClose(handle);
            return (data.Attributes & 0x400) != 0 ? data.Reserved0 : 0;
        }

        public static string GetTarget(string path)
        {
            // FILE_READ_ATTRIBUTES, share all, OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS.
            using (SafeFileHandle handle = CreateFileW(path, 0x80, 7, IntPtr.Zero, 3, 0x00200000 | 0x02000000, IntPtr.Zero))
            {
                if (handle.IsInvalid)
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                byte[] buffer = new byte[16384];
                uint returned;
                if (!DeviceIoControl(handle, 0x000900A8, IntPtr.Zero, 0, buffer, (uint)buffer.Length, out returned, IntPtr.Zero))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                uint tag = BitConverter.ToUInt32(buffer, 0);
                int pathBuffer = tag == 0xA000000C ? 20 : 16;
                if (tag != 0xA0000003 && tag != 0xA000000C)
                    return null;
                int substituteOffset = BitConverter.ToUInt16(buffer, 8);
                int substituteLength = BitConverter.ToUInt16(buffer, 10);
                int printOffset = BitConverter.ToUInt16(buffer, 12);
                int printLength = BitConverter.ToUInt16(buffer, 14);
                string print = Encoding.Unicode.GetString(buffer, pathBuffer + printOffset, printLength);
                if (print.Length > 0)
                    return print;
                return Encoding.Unicode.GetString(buffer, pathBuffer + substituteOffset, substituteLength);
            }
        }
    }
}
'@
  }

  $_tag = [WinkitImport.ReparsePoint]::GetTag($Path)
  $_kind = 'Other'
  if ($_tag -eq [uint32]'0xA0000003') {
    $_kind = 'Junction'
  }
  elseif ($_tag -eq [uint32]'0xA000000C') {
    $_kind = 'SymbolicLink'
  }

  $_target = $null
  if ($_kind -ne 'Other') {
    $_target = [WinkitImport.ReparsePoint]::GetTarget($Path)
  }

  [PSCustomObject]@{
    Tag    = $_tag
    Kind   = $_kind
    Target = $_target
  }
}

function Get-ImportLinkTarget {
  param (
    [object]
    $Item
  )

  $_target = [string](Get-ImportReparseInfo -Path $Item.FullName).Target
  if ([string]::IsNullOrWhiteSpace($_target)) {
    return $null
  }

  # Junction targets may carry the NT or Win32 long-path prefix.
  $_target = $_target -replace '^\\\?\?\\', '' -replace '^\\\\\?\\', ''
  if (-not [IO.Path]::IsPathRooted($_target)) {
    return $null
  }

  return [IO.Path]::GetFullPath($_target).TrimEnd('\')
}

function Get-ImportSystemJunctionReason {
  param (
    [object]
    $Item,

    [string]
    $Root,

    [string]
    $ProfileRoot
  )

  # Windows creates hidden compatibility junctions such as Documents\My Pictures (localized, for example
  # "Eigene Bilder"). They are recognized by their properties, never by name. Returns $null for one of them,
  # otherwise the reason the link is not allowed.
  $_hiddenSystem = [IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System
  $_kind = (Get-ImportReparseInfo -Path $Item.FullName).Kind
  if ($_kind -ne 'Junction') {
    return "unsupported link ($_kind); only Windows system junctions are allowed in the destination"
  }

  if (($Item.Attributes -band $_hiddenSystem) -ne $_hiddenSystem) {
    return 'junction without the Hidden and System attributes, so it is not a Windows system junction'
  }

  $_parent = Split-Path -Path $Item.FullName -Parent
  if (-not $_parent.Equals($Root.TrimEnd('\'), [StringComparison]::OrdinalIgnoreCase)) {
    return 'Windows system junction outside the allowed position directly below the destination folder'
  }

  $_target = Get-ImportLinkTarget -Item $Item
  if ([string]::IsNullOrWhiteSpace($ProfileRoot) -or $null -eq $_target -or
    -not (Test-ImportPathWithin -Path $_target -Root $ProfileRoot) -or $_target.Equals($ProfileRoot, [StringComparison]::OrdinalIgnoreCase)) {
    return "system junction whose target '$_target' is not a folder inside the target profile"
  }

  return $null
}

function Get-ImportInventory {
  param (
    [string]
    $Root,

    [switch]
    $Destination,

    [string[]]
    $ExcludeDirectory = @(),

    [string]
    $ProfileRoot
  )

  $_files = New-Object System.Collections.ArrayList
  $_directories = New-Object System.Collections.ArrayList
  $_excluded = New-Object System.Collections.ArrayList
  $_pending = New-Object 'System.Collections.Generic.Queue[string]'
  $_pending.Enqueue($Root)

  while ($_pending.Count -gt 0) {
    $_directory = $_pending.Dequeue()
    Assert-ImportPath -Path $_directory
    $null = $_directories.Add($_directory)

    foreach ($_item in @(Get-ChildItem -LiteralPath $_directory -Force)) {
      $_attributes = $_item.Attributes
      $_relative = $_item.FullName.Substring($Root.Length).TrimStart('\')
      if (-not $_item.PSIsContainer -and $_item.Name -in @('desktop.ini', 'Thumbs.db')) {
        $null = $_excluded.Add([PSCustomObject]@{
            Path        = $_item.FullName
            Reason      = 'ExplorerMetadata'
            IsDirectory = $false
          })
        continue
      }

      if (($_attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
        # Destination: only Windows' own compatibility junctions are tolerated, and they are never traversed.
        if ($Destination) {
          $_reason = Get-ImportSystemJunctionReason -Item $_item -Root $Root -ProfileRoot $ProfileRoot
          if ($null -ne $_reason) {
            throw "Unsupported destination link: $($_item.FullName) is a $_reason."
          }

          $null = $_excluded.Add([PSCustomObject]@{
              Path        = $_item.FullName
              Reason      = 'SystemJunction'
              IsDirectory = $true
              Target      = Get-ImportLinkTarget -Item $_item
            })
          continue
        }

        if ((Get-ImportReparseInfo -Path $_item.FullName).Kind -notin @('Junction', 'SymbolicLink')) {
          throw "Unsupported source item: $($_item.FullName) is a reparse point that is neither a junction nor a symbolic link, for example a cloud placeholder."
        }

        $null = $_excluded.Add([PSCustomObject]@{
            Path        = $_item.FullName
            Reason      = 'Link'
            IsDirectory = [bool]$_item.PSIsContainer
          })
        continue
      }

      if (($_attributes -band [IO.FileAttributes]::Encrypted) -ne 0 -or
        ($_attributes -band [IO.FileAttributes]::Offline) -ne 0) {
        throw "Decrypt or hydrate this item before importing: $($_item.FullName)"
      }

      if ($_item.PSIsContainer) {
        # A nested source belongs to its own mapping; the outer mapping neither copies nor cleans it.
        $_isNested = @($ExcludeDirectory | Where-Object { $_.Equals($_item.FullName, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0
        if ($_isNested) {
          $null = $_excluded.Add([PSCustomObject]@{
              Path        = $_item.FullName
              Reason      = 'NestedMapping'
              IsDirectory = $true
            })
          continue
        }

        if (-not $Destination -and $_item.Name -in @('AppData', 'Application Data', 'Local Settings')) {
          $null = $_excluded.Add([PSCustomObject]@{
              Path        = $_item.FullName
              Reason      = 'ProfileData'
              IsDirectory = $true
            })
          continue
        }

        $_pending.Enqueue($_item.FullName)
        continue
      }

      if (-not $Destination -and ($_item.Extension -in @('.pst', '.ost') -or $_item.Name -match '^(NTUSER\.|UsrClass\.)')) {
        $null = $_excluded.Add([PSCustomObject]@{
            Path        = $_item.FullName
            Reason      = 'MailOrRegistry'
            IsDirectory = $false
            Length      = [long]$_item.Length
          })
        continue
      }

      $null = $_files.Add([PSCustomObject]@{
          RelativePath = $_relative
          Length       = [long]$_item.Length
          SHA256       = $null
        })
    }
  }

  return [PSCustomObject]@{
    Files       = @($_files.ToArray())
    Directories = @($_directories.ToArray())
    Excluded    = @($_excluded.ToArray())
  }
}

function Get-ImportWarning {
  param (
    [string]
    $Root,

    [object]
    $Inventory
  )

  foreach ($_file in $Inventory.Files) {
    $_name = [IO.Path]::GetFileName($_file.RelativePath)
    if ([IO.Path]::GetExtension($_name) -in @('.csv', '.txt', '.json', '.xlsx') -and
      $_name -match 'passw|kennw|password|logins') {
      [PSCustomObject]@{
        Kind    = 'CredentialExport'
        Path    = Join-Path $Root $_file.RelativePath
        Bytes   = $_file.Length
        Message = 'Possible plaintext credential export. Review before importing.'
      }
    }
  }

  foreach ($_file in $Inventory.Excluded) {
    if (-not $_file.IsDirectory -and [IO.Path]::GetExtension($_file.Path) -in @('.pst', '.ost')) {
      [PSCustomObject]@{
        Kind    = 'ExcludedMail'
        Path    = $_file.Path
        Bytes   = $_file.Length
        Message = 'Mail data is excluded from this import. Decide how to migrate or retain it.'
      }
    }
  }
}

function Get-ImportLongPath {
  param (
    [string]
    $SourceRoot,

    [string]
    $DestinationRoot,

    [string[]]
    $ExcludeDirectory = @()
  )

  $_arguments = @(
    $SourceRoot,
    $DestinationRoot,
    '/L',
    '/E',
    '/NJH',
    '/NJS',
    '/FP',
    '/BYTES',
    '/NC',
    '/NS',
    '/NP',
    '/XJ'
  )
  if ($ExcludeDirectory.Count -gt 0) {
    $_arguments += @('/XD') + $ExcludeDirectory
  }

  $_result = Invoke-SafeProcess -FilePath "$env:SystemRoot\System32\robocopy.exe" -ArgumentList $_arguments -AsResult -ErrorAction Stop
  if ($_result.TimedOut -or $_result.Cancelled -or $null -eq $_result.ExitCode -or $_result.ExitCode -lt 0 -or $_result.ExitCode -ge 8) {
    throw "Destination path preflight failed for $SourceRoot (robocopy exit $($_result.ExitCode))."
  }

  $_sourceRoot = [IO.Path]::GetFullPath($SourceRoot).TrimEnd('\')
  $_destinationRoot = [IO.Path]::GetFullPath($DestinationRoot).TrimEnd('\')
  $_seen = @{}
  $_longPaths = New-Object System.Collections.ArrayList
  foreach ($_line in ($_result.StdOut -split "`r?`n")) {
    if ($_line -notmatch '([A-Za-z]:\\[^\r\n]+?)\s*$') {
      continue
    }

    $_sourcePath = $Matches[1].TrimEnd()
    $_isDirectory = $false
    if ($_sourcePath.EndsWith('\')) {
      $_isDirectory = $true
      $_sourcePath = $_sourcePath.TrimEnd('\')
    }
    if (-not $_sourcePath.StartsWith($_sourceRoot, [StringComparison]::OrdinalIgnoreCase)) {
      continue
    }

    $_relative = $_sourcePath.Substring($_sourceRoot.Length).TrimStart('\')
    $_destinationPath = $_destinationRoot
    if ($_relative) {
      $_destinationPath = Join-Path $_destinationRoot $_relative
    }

    $_limit = 259
    if ($_isDirectory) {
      $_limit = 247
    }
    if ($_destinationPath.Length -gt $_limit -and -not $_seen.ContainsKey($_destinationPath)) {
      $_seen[$_destinationPath] = $true
      $null = $_longPaths.Add([PSCustomObject]@{
          Source      = $_sourcePath
          Destination = $_destinationPath
          Length      = $_destinationPath.Length
          Limit       = $_limit
          IsDirectory = $_isDirectory
        })
    }
  }

  return @($_longPaths.ToArray())
}

function Assert-ImportPermission {
  param (
    [string]
    $Path,

    [string]
    $SID,

    [switch]
    $RequireOwner,

    [switch]
    $RequireInheritance
  )

  $_acl = Get-Acl -LiteralPath $Path
  $_rules = @($_acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]))
  if (@($_rules | Where-Object AccessControlType -EQ Deny).Count -gt 0) {
    throw "A deny ACL prevents conservative permission verification: $Path"
  }

  $_rights = [Security.AccessControl.FileSystemRights]0
  foreach ($_rule in $_rules) {
    if ($_rule.IdentityReference.Value -eq $SID -and
      ($_rule.PropagationFlags -band [Security.AccessControl.PropagationFlags]::InheritOnly) -eq 0) {
      $_inherits = ($_rule.InheritanceFlags -band [Security.AccessControl.InheritanceFlags]::ContainerInherit) -ne 0 -and
      ($_rule.InheritanceFlags -band [Security.AccessControl.InheritanceFlags]::ObjectInherit) -ne 0
      if (-not $RequireInheritance -or $_inherits) {
        $_rights = $_rights -bor $_rule.FileSystemRights
      }
    }
  }

  $_needed = [Security.AccessControl.FileSystemRights]::Modify
  if (($_rights -band $_needed) -ne $_needed) {
    throw "The target SID lacks a verified Modify grant on '$Path'. Repair the target profile permissions first."
  }

  if ($RequireOwner -and $_acl.GetOwner([Security.Principal.SecurityIdentifier]).Value -ne $SID) {
    throw "Owner verification failed on '$Path'."
  }
}

function Invoke-ImportPermission {
  param (
    [string]
    $Path,

    [string]
    $SID,

    [string]
    $LogPrefix,

    [string[]]
    $SystemJunction = @()
  )

  # The caller checks the destination tree for links before recursive icacls; only Windows system junctions
  # directly below the root are tolerated. A recursive call on the root would reach them and, with /L, replace
  # their deny entry, so the root is then reset on its own and each other direct child recursively.
  $_targets = New-Object System.Collections.ArrayList
  if ($SystemJunction.Count -eq 0) {
    $null = $_targets.Add([PSCustomObject]@{
        Path      = $Path
        Recursive = $true
      })
  }
  else {
    $null = $_targets.Add([PSCustomObject]@{
        Path      = $Path
        Recursive = $false
      })
    foreach ($_child in @(Get-ChildItem -LiteralPath $Path -Force)) {
      $_isJunction = @($SystemJunction | Where-Object { $_.Equals($_child.FullName, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0
      if (-not $_isJunction) {
        $null = $_targets.Add([PSCustomObject]@{
            Path      = $_child.FullName
            Recursive = [bool]$_child.PSIsContainer
          })
      }
    }
  }

  $_index = 0
  foreach ($_target in $_targets) {
    $_recursion = @()
    if ($_target.Recursive) {
      $_recursion = @('/T')
    }

    $_commands = @(
      (@('/reset') + $_recursion + @('/C', '/L', '/Q')),
      (@('/setowner', "*$SID") + $_recursion + @('/C', '/L', '/Q'))
    )
    foreach ($_command in $_commands) {
      $_arguments = @($_target.Path) + $_command
      $_process = Invoke-SafeProcess -FilePath "$env:SystemRoot\System32\icacls.exe" -ArgumentList $_arguments -AsResult
      [IO.File]::WriteAllText("$LogPrefix-$_index.log", $_process.StdOut + $_process.StdErr)
      if ($_process.TimedOut -or $_process.Cancelled -or $_process.ExitCode -ne 0) {
        throw "icacls failed on '$($_target.Path)' (exit $($_process.ExitCode)); inspect $LogPrefix-$_index.log."
      }

      # /C can return success despite individual failures. English and German summaries
      # are recognized explicitly; stderr also catches errors on other Windows languages.
      $_failedCount = 0
      foreach ($_match in [regex]::Matches($_process.StdOut, '(?im)(?:Failed processing\s+(\d+)\s+files|bei\s+(\d+)\s+Dateien\s+ist ein Verarbeitungsfehler aufgetreten)')) {
        $_failedCount += [int]($_match.Groups[1].Value + $_match.Groups[2].Value)
      }

      if ($_failedCount -gt 0 -or -not [string]::IsNullOrWhiteSpace($_process.StdErr)) {
        [PSCustomObject]@{
          Kind    = 'Permission'
          Path    = $_target.Path
          Bytes   = $null
          Message = "icacls reported individual failures; inspect $LogPrefix-$_index.log."
        }
      }

      $_index++
    }
  }
}

function Get-ImportJunctionState {
  param (
    [string[]]
    $Path = @(),

    [string]
    $LogPrefix
  )

  # The security descriptor is read from the link itself with icacls /L; .NET ACL calls follow the junction.
  $_states = New-Object System.Collections.ArrayList
  $_index = 0
  foreach ($_junction in $Path) {
    $_item = Get-Item -LiteralPath $_junction -Force
    $_saved = "$LogPrefix-$_index.acl"
    $_process = Invoke-SafeProcess -FilePath "$env:SystemRoot\System32\icacls.exe" -ArgumentList @($_junction, '/save', $_saved, '/L', '/Q') -AsResult
    if ($_process.TimedOut -or $_process.Cancelled -or $_process.ExitCode -ne 0) {
      throw "Could not read the security descriptor of the Windows system junction '$_junction' (icacls exit $($_process.ExitCode))."
    }

    $_sddl = @(Get-Content -LiteralPath $_saved -Encoding Unicode | Where-Object { $_ -match '^[OGDS]:' }) | Select-Object -First 1
    $null = $_states.Add([PSCustomObject]@{
        Path       = $_junction
        Target     = Get-ImportLinkTarget -Item $_item
        Attributes = [int]$_item.Attributes
        Sddl       = [string]$_sddl
      })
    $_index++
  }

  return @($_states.ToArray())
}

function Assert-ImportJunctionUnchanged {
  param (
    [object[]]
    $Before = @(),

    [string]
    $LogPrefix
  )

  $_after = @(Get-ImportJunctionState -Path @($Before | ForEach-Object { $_.Path }) -LogPrefix $LogPrefix)
  for ($_index = 0; $_index -lt $Before.Count; $_index++) {
    foreach ($_property in @('Target', 'Attributes', 'Sddl')) {
      if ([string]$Before[$_index].$_property -cne [string]$_after[$_index].$_property) {
        throw "The Windows system junction '$($Before[$_index].Path)' changed during the import ($_property was '$($Before[$_index].$_property)', now '$($_after[$_index].$_property)')."
      }
    }
  }
}

function Assert-ImportContent {
  param (
    [object]
    $Entry
  )

  $_current = Get-ImportInventory -Root $Entry.Source -ExcludeDirectory $Entry.Exclude
  if ($_current.Files.Count -ne $Entry.Inventory.Files.Count -or
    $_current.Directories.Count -ne $Entry.Inventory.Directories.Count -or
    (@($_current.Files.RelativePath | Sort-Object) -join "`n") -cne
    (@($Entry.Inventory.Files.RelativePath | Sort-Object) -join "`n")) {
    throw "Source inventory changed during import: $($Entry.Source)"
  }

  foreach ($_directory in $Entry.Inventory.Directories) {
    $_relative = $_directory.Substring($Entry.Source.Length).TrimStart('\')
    $_targetDirectory = $Entry.Destination
    if ($_relative) {
      $_targetDirectory = Join-Path $Entry.Destination $_relative
    }

    Assert-ImportPath -Path $_targetDirectory
    if (-not (Test-Path -LiteralPath $_targetDirectory -PathType Container)) {
      throw "Expected destination directory is missing: $_targetDirectory"
    }
  }

  foreach ($_file in $Entry.Inventory.Files) {
    $_sourceFile = Join-Path $Entry.Source $_file.RelativePath
    $_destinationFile = Join-Path $Entry.Destination $_file.RelativePath
    foreach ($_path in @($_sourceFile, $_destinationFile)) {
      Assert-ImportPath -Path $_path
      $_item = Get-Item -LiteralPath $_path -Force
      if ($_item.PSIsContainer -or $_item.Length -ne $_file.Length -or
        (Get-FileHash -LiteralPath $_path -Algorithm SHA256).Hash -ne $_file.SHA256) {
        throw "SHA-256/length verification failed: $_path"
      }
    }
  }
}

function Read-ImportFolderMap {
  param (
    [string]
    $Path
  )

  $_resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
  if (-not (Test-Path -LiteralPath $_resolved -PathType Leaf)) {
    throw "Folder map not found: $_resolved"
  }

  try {
    $_document = Get-Content -LiteralPath $_resolved -Raw -Encoding UTF8 | ConvertFrom-Json
  }
  catch {
    throw "Could not read the folder map ${_resolved}: $($_.Exception.Message)"
  }

  if ([string]$_document.SchemaVersion -ne '1') {
    throw "Unsupported folder map schema version '$($_document.SchemaVersion)': $_resolved"
  }

  $_mappings = New-Object System.Collections.ArrayList
  foreach ($_entry in @($_document.Mappings)) {
    if ($null -eq $_entry) {
      continue
    }

    $_entrySource = [string]$_entry.Source
    $_entryTarget = [string]$_entry.Target
    if ([string]::IsNullOrWhiteSpace($_entrySource) -or [string]::IsNullOrWhiteSpace($_entryTarget)) {
      throw "Every folder map entry needs a Source and a Target: $_resolved"
    }

    $null = $_mappings.Add([PSCustomObject]@{
        Source   = $_entrySource
        Target   = $_entryTarget
        Required = $true
      })
  }

  if ($_mappings.Count -eq 0) {
    throw "The folder map contains no mappings: $_resolved"
  }

  return [PSCustomObject]@{
    Path     = $_resolved
    Mappings = @($_mappings.ToArray())
    Notes    = @($_document.Notes | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
  }
}

function Resolve-ImportMappingLayout {
  param (
    [object[]]
    $Mapping
  )

  # Identical roots would copy or verify the same data twice.
  for ($_left = 0; $_left -lt $Mapping.Count; $_left++) {
    for ($_right = $_left + 1; $_right -lt $Mapping.Count; $_right++) {
      if ($Mapping[$_left].Source.Equals($Mapping[$_right].Source, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Two mappings use the same source directory: $($Mapping[$_left].Source)"
      }

      if ($Mapping[$_left].Destination.Equals($Mapping[$_right].Destination, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Two mappings use the same destination directory: $($Mapping[$_left].Destination)"
      }
    }
  }

  # A source inside another source is copied by its own mapping only.
  foreach ($_outer in $Mapping) {
    $_outer.Exclude = @(
      $Mapping |
        Where-Object { $_ -ne $_outer -and (Test-ImportPathWithin -Path $_.Source -Root $_outer.Source) } |
        ForEach-Object { $_.Source }
    )
  }

  # A destination inside another destination must not receive data the outer mapping also copies.
  foreach ($_outer in $Mapping) {
    foreach ($_inner in $Mapping) {
      if ($_inner -eq $_outer -or -not (Test-ImportPathWithin -Path $_inner.Destination -Root $_outer.Destination)) {
        continue
      }

      $_relative = $_inner.Destination.Substring($_outer.Destination.Length).TrimStart('\')
      $_shadow = Join-Path $_outer.Source $_relative
      $_isExcluded = @($_outer.Exclude | Where-Object { Test-ImportPathWithin -Path $_shadow -Root $_ }).Count -gt 0
      if (-not $_isExcluded -and (Test-Path -LiteralPath $_shadow)) {
        throw "Mapping $($_inner.Source) -> $($_inner.Destination) collides with $_shadow, which $($_outer.Source) also copies there."
      }
    }
  }
}

function Write-ImportAudit {
  param (
    [object]
    $Manifest,

    [System.Collections.ArrayList]
    $Results,

    [string]
    $Directory
  )

  Assert-ImportPath -Path $Directory
  $_json = ConvertTo-FormattedJson -InputObject $Manifest -Depth 12
  [IO.File]::WriteAllText((Join-Path $Directory 'manifest.json'), $_json, (New-Object Text.UTF8Encoding($true)))
  # Keep the detailed plan in the manifest and PassThru output, not in every audit summary.
  $_logResults = @($Results | Select-Object * -ExcludeProperty Plan, Warnings)
  $null = Write-OperationResultLog -Results $_logResults -Path (Join-Path $Directory 'operations.jsonl') `
    -ScriptName 'Import-UserProfileData' -RunId $Manifest.RunId
}

function Initialize-ImportReport {
  param (
    [string]
    $Path
  )

  # The report is wanted output even in a dry run, where WhatIf is on.
  $null = New-Item -ItemType Directory -Path $Path -WhatIf:$false
  $_acl = New-Object Security.AccessControl.DirectorySecurity
  $_acl.SetAccessRuleProtection($true, $false)
  $_identities = @(
    'S-1-5-18',
    'S-1-5-32-544',
    [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
  )
  foreach ($_identity in @($_identities | Select-Object -Unique)) {
    $_sid = New-Object Security.Principal.SecurityIdentifier($_identity)
    $_rule = New-Object Security.AccessControl.FileSystemAccessRule(
      $_sid,
      [Security.AccessControl.FileSystemRights]::FullControl,
      [Security.AccessControl.InheritanceFlags]'ContainerInherit, ObjectInherit',
      [Security.AccessControl.PropagationFlags]::None,
      [Security.AccessControl.AccessControlType]::Allow
    )
    $_acl.AddAccessRule($_rule)
  }

  Set-Acl -LiteralPath $Path -AclObject $_acl -WhatIf:$false
}

$_progress = New-OperationProgress -Activity 'Import user profile data' -Id 31

try {
  if (-not (Test-Elevation)) {
    throw 'Run this script in an elevated PowerShell session.'
  }

  $_folderMap = $null
  if (-not [string]::IsNullOrWhiteSpace($FolderMapPath)) {
    if ($PSBoundParameters.ContainsKey('Folder') -or $PSBoundParameters.ContainsKey('FolderMap')) {
      throw 'Use -FolderMapPath on its own; it replaces -Folder and -FolderMap.'
    }

    $_folderMap = Read-ImportFolderMap -Path $FolderMapPath
  }

  $_source = Resolve-ImportPath -Path $SourcePath
  if (-not (Test-Path -LiteralPath $_source -PathType Container)) {
    throw "Extract the backup first; SourcePath must be a directory: $_source"
  }

  $_profile = Get-ImportProfile -User $TargetUser
  $_reportRoot = Resolve-ImportPath -Path $ReportDirectory
  foreach ($_pair in @(@($_source, $_profile.Path), @($_source, $_reportRoot), @($_profile.Path, $_reportRoot))) {
    if ((Test-ImportPathWithin -Path $_pair[0] -Root $_pair[1]) -or
      (Test-ImportPathWithin -Path $_pair[1] -Root $_pair[0])) {
      throw 'Source, target profile, and report directories must not overlap.'
    }
  }

  $null = Get-ImportVolume -Path $_source
  $_volume = Get-ImportVolume -Path $_profile.Path
  $null = Get-ImportVolume -Path $_reportRoot
  Assert-ImportPermission -Path $_profile.Path -SID $_profile.SID -RequireInheritance

  # Collect mappings from the inventory's folder map or from -Folder/-FolderMap.
  $_mappings = New-Object System.Collections.ArrayList
  if ($_folderMap) {
    foreach ($_note in $_folderMap.Notes) {
      Write-Log -Message "Folder map note: $_note" -Color Yellow
    }

    foreach ($_entry in $_folderMap.Mappings) {
      $null = $_mappings.Add($_entry)
    }
  }
  else {
    foreach ($_name in $Folder) {
      $null = $_mappings.Add([PSCustomObject]@{
          Source   = $_name
          Target   = $_name
          Required = $PSBoundParameters.ContainsKey('Folder')
        })
    }

    foreach ($_name in @($FolderMap.Keys | Sort-Object)) {
      $null = $_mappings.Add([PSCustomObject]@{
          Source   = [string]$_name
          Target   = [string]$FolderMap[$_name]
          Required = $true
        })
    }
  }

  # Resolve every mapping first so nested sources can be excluded from their outer mapping.
  $_resolved = New-Object System.Collections.ArrayList
  foreach ($_mapping in $_mappings) {
    $_from = Join-ImportDataPath -Root $_source -RelativePath $_mapping.Source
    $_to = Join-ImportDataPath -Root $_profile.Path -RelativePath $_mapping.Target
    Assert-ImportPath -Path $_from
    Assert-ImportPath -Path $_to
    if (-not (Test-Path -LiteralPath $_from -PathType Container)) {
      if ($_mapping.Required) {
        throw "Selected source directory does not exist: $_from"
      }

      Add-OperationResult -Results $_results -Target $_from -Action 'Plan' -Status 'Skipped' -Detail 'Default folder is absent.'
      continue
    }

    $null = $_resolved.Add([PSCustomObject]@{
        Source      = $_from
        Destination = $_to
        Exclude     = @()
      })
  }

  Resolve-ImportMappingLayout -Mapping @($_resolved.ToArray())

  $_bytes = [long]0
  $_fileCount = 0
  foreach ($_mapping in $_resolved) {
    $_from = $_mapping.Source
    $_to = $_mapping.Destination
    $_exclude = @($_mapping.Exclude)

    # Check the destination's links first: robocopy cannot list through a system junction's deny entry.
    $_systemJunctions = @()
    if (Test-Path -LiteralPath $_to) {
      if (-not (Test-Path -LiteralPath $_to -PathType Container)) {
        throw "A file occupies the destination directory: $_to"
      }

      $_destinationCheck = Get-ImportInventory -Root $_to -Destination -ProfileRoot $_profile.Path
      $_systemJunctions = @($_destinationCheck.Excluded | Where-Object { $_.Reason -eq 'SystemJunction' } | ForEach-Object { $_.Path })
    }

    # Windows system junctions are left alone; staged data with the same name would be written through one.
    foreach ($_junction in $_systemJunctions) {
      $_shadow = Join-Path $_from (Split-Path -Path $_junction -Leaf)
      if (Test-Path -LiteralPath $_shadow) {
        $_shadowItem = Get-Item -LiteralPath $_shadow -Force
        if (($_shadowItem.Attributes -band [IO.FileAttributes]::ReparsePoint) -eq 0) {
          throw "Staged item '$_shadow' has the same name as the Windows system junction '$_junction' in the target profile and would be copied through it. Rename the staged item or map it to another folder."
        }
      }
    }

    if ($_systemJunctions.Count -gt 0) {
      Write-Log -Message "Leaving $($_systemJunctions.Count) Windows system junction(s) in $_to untouched: $((@($_systemJunctions | ForEach-Object { Split-Path -Path $_ -Leaf })) -join ', ')" -Color Gray
    }

    Write-Log -Message "Checking destination path lengths: $_from -> $_to" -Color Gray
    $_longPaths = @(Get-ImportLongPath -SourceRoot $_from -DestinationRoot $_to -ExcludeDirectory $_exclude)
    if ($_longPaths.Count -gt 0) {
      $_details = @($_longPaths | Select-Object -First 20 | ForEach-Object {
          '{0} ({1}/{2})' -f $_.Destination, $_.Length, $_.Limit
        }) -join "`n"
      throw "Destination paths exceed the supported length limit:`n$_details"
    }

    Write-OperationProgress -Context $_progress -Status "Inventorying $_from" -Force
    $_inventory = Get-ImportInventory -Root $_from -ExcludeDirectory $_exclude
    foreach ($_warning in @(Get-ImportWarning -Root $_from -Inventory $_inventory)) {
      $null = $_warnings.Add($_warning)
    }

    $_parent = Split-Path -Path $_to -Parent
    while (-not (Test-Path -LiteralPath $_parent)) {
      $_parent = Split-Path -Path $_parent -Parent
    }
    Assert-ImportPermission -Path $_parent -SID $_profile.SID -RequireInheritance

    foreach ($_directory in $_inventory.Directories) {
      $_relative = $_directory.Substring($_from.Length).TrimStart('\')
      $_targetDirectory = $_to
      if ($_relative) {
        $_targetDirectory = Join-Path $_to $_relative
      }

      if (Test-Path -LiteralPath $_targetDirectory -PathType Leaf) {
        throw "A destination file conflicts with a source directory: $_targetDirectory"
      }
    }

    $_checked = 0
    foreach ($_file in $_inventory.Files) {
      $_checked++
      Write-OperationProgress -Context $_progress -Current $_checked -Total $_inventory.Files.Count `
        -Status "Checking files in $_from" -CurrentOperation $_file.RelativePath
      $_sourceFile = Join-Path $_from $_file.RelativePath
      $_file.SHA256 = (Get-FileHash -LiteralPath $_sourceFile -Algorithm SHA256).Hash
      $_targetFile = Join-Path $_to $_file.RelativePath
      if (Test-Path -LiteralPath $_targetFile) {
        $_targetItem = Get-Item -LiteralPath $_targetFile -Force
        if ($_targetItem.PSIsContainer) {
          throw "A destination directory conflicts with a source file: $_targetFile"
        }

        if (-not $Overwrite -and ($_targetItem.Length -ne $_file.Length -or
            (Get-FileHash -LiteralPath $_targetFile -Algorithm SHA256).Hash -ne $_file.SHA256)) {
          throw "Destination content conflict: $_targetFile. Review it before using -Overwrite."
        }
      }

      $_bytes += $_file.Length
      $_fileCount++
    }

    $null = $_plan.Add([PSCustomObject]@{
        Source          = $_from
        Destination     = $_to
        Exclude         = $_exclude
        Inventory       = $_inventory
        SystemJunctions = $_systemJunctions
        Status          = 'Planned'
        ExitCode        = $null
        CopyLog         = $null
      })
    Add-OperationResult -Results $_results -Target $_to -Source $_from -Action 'Plan' -Status 'Completed' -Property @{
      Files    = $_inventory.Files.Count
      Excluded = $_inventory.Excluded.Count
    }
  }

  if ($_plan.Count -eq 0) {
    throw 'No selected source folders exist. Point SourcePath at the extracted old user directory.'
  }
  if ($_volume.AvailableFreeSpace -lt ($_bytes + $ReserveBytes)) {
    throw "Insufficient target disk space: need at least $($_bytes + $ReserveBytes) free bytes."
  }

  $_folderMapPath = $null
  $_folderMapNotes = @()
  if ($_folderMap) {
    $_folderMapPath = $_folderMap.Path
    $_folderMapNotes = @($_folderMap.Notes)
  }

  $_manifest = [ordered]@{
    SchemaVersion = 1
    RunId         = $_runId
    StartedAtUtc  = $_startedAt
    FinishedAtUtc = $null
    Actor         = $_actor
    Machine       = $env:COMPUTERNAME
    SourcePath    = $_source
    FolderMapPath = $_folderMapPath
    FolderMapNote = $_folderMapNotes
    Target        = $_profile
    Files         = $_fileCount
    Bytes         = $_bytes
    Overwrite     = [bool]$Overwrite
    RemoveSource  = [bool]$RemoveSource
    Status        = 'Planned'
    Error         = $null
    Plan          = @($_plan.ToArray())
    Warnings      = @($_warnings.ToArray())
  }

  if ($_warnings.Count -gt 0) {
    Write-Log -Message 'Warnings (review before importing):' -Color Yellow
    foreach ($_warning in $_warnings) {
      Write-Log -Message "$($_warning.Message) $($_warning.Path) ($($_warning.Bytes) bytes)" -Color Yellow
    }
  }

  if ($PSCmdlet.ShouldProcess($_profile.Path, "Import $_fileCount files and reset permissions/ownership in $($_plan.Count) selected data folders")) {
    Assert-ImportProfileUnchanged -TargetProfile $_profile
    $_runDirectory = Join-Path $_reportRoot $_runId
    Assert-ImportPath -Path $_runDirectory
    Initialize-ImportReport -Path $_runDirectory
    $_manifestPath = Join-Path $_runDirectory 'manifest.json'
    $_manifest.Status = 'Started'
    Write-ImportAudit -Manifest $_manifest -Results $_results -Directory $_runDirectory

    $_index = 0
    foreach ($_entry in $_plan) {
      Assert-ImportProfileUnchanged -TargetProfile $_profile
      Assert-ImportPath -Path $_entry.Source
      Assert-ImportPath -Path $_entry.Destination
      # Recheck destination links immediately before invoking a recursive native tool.
      if (Test-Path -LiteralPath $_entry.Destination) {
        $null = Get-ImportInventory -Root $_entry.Destination -Destination -ProfileRoot $_profile.Path
      }

      $_index++

      # Record the Windows system junctions so the run can prove they were not changed.
      $_junctionsBefore = @(Get-ImportJunctionState -Path $_entry.SystemJunctions -LogPrefix (Join-Path $_runDirectory "junctions-before-$_index"))
      $_entry.CopyLog = Join-Path $_runDirectory "robocopy-$_index.log"
      $_arguments = @(
        $_entry.Source,
        $_entry.Destination,
        '/E',
        '/COPY:DAT',
        '/DCOPY:DAT',
        '/XJ',
        '/XJD',
        '/XJF',
        '/R:1',
        '/W:1',
        '/IS',
        '/IT',
        '/IM',
        '/NP',
        "/UNILOG:$($_entry.CopyLog)",
        '/XF',
        '*.pst',
        '*.ost',
        'NTUSER.*',
        'UsrClass.*'
      )
      $_arguments += @($_entry.Inventory.Excluded | Where-Object { -not $_.IsDirectory } | ForEach-Object { $_.Path })
      # Destination system junctions are excluded by full path as well, so robocopy never writes into them.
      $_excludedDirectories = @($_entry.Inventory.Excluded | Where-Object IsDirectory | ForEach-Object { $_.Path }) + @($_entry.SystemJunctions)
      if ($_excludedDirectories.Count -gt 0) {
        $_arguments += @('/XD') + $_excludedDirectories
      }

      # Keep argument growth bounded rather than silently dropping exclusions.
      if (($_arguments -join ' ').Length -gt 24000) {
        throw 'Too many excluded paths for a safe robocopy command; split the selected folders into smaller imports.'
      }

      Write-OperationProgress -Context $_progress -Status "Copying folder $_index of $($_plan.Count)" `
        -CurrentOperation $_entry.Source -Force
      $_entry.Status = 'Copying'
      Write-ImportAudit -Manifest $_manifest -Results $_results -Directory $_runDirectory
      $_copy = Invoke-SafeProcess -FilePath "$env:SystemRoot\System32\robocopy.exe" -ArgumentList $_arguments -AsResult
      $_entry.ExitCode = $_copy.ExitCode
      $_meaning = Convert-RobocopyExitCode -ExitCode $_copy.ExitCode
      if ($_copy.TimedOut -or $_copy.Cancelled -or $_copy.ExitCode -lt 0 -or $_copy.ExitCode -ge 8) {
        throw "Robocopy failed: $_meaning (exit $($_copy.ExitCode)); see $($_entry.CopyLog)."
      }

      Write-OperationProgress -Context $_progress -Status "Verifying copied files in folder $_index of $($_plan.Count)" `
        -CurrentOperation $_entry.Destination -Force
      $_destinationInventory = Get-ImportInventory -Root $_entry.Destination -Destination -ProfileRoot $_profile.Path
      $_junctionsAfter = @($_destinationInventory.Excluded | Where-Object { $_.Reason -eq 'SystemJunction' } | ForEach-Object { $_.Path })
      foreach ($_junction in $_junctionsAfter) {
        if (@($_entry.SystemJunctions | Where-Object { $_.Equals($_junction, [StringComparison]::OrdinalIgnoreCase) }).Count -eq 0) {
          throw "A Windows system junction appeared in the destination during the copy: $_junction"
        }
      }

      Assert-ImportContent -Entry $_entry
      Assert-ImportProfileUnchanged -TargetProfile $_profile
      Write-OperationProgress -Context $_progress -Status "Applying permissions to folder $_index of $($_plan.Count)" `
        -CurrentOperation $_entry.Destination -Force
      $_permissionParameters = @{
        Path           = $_entry.Destination
        SID            = $_profile.SID
        LogPrefix      = Join-Path $_runDirectory "permissions-$_index"
        SystemJunction = $_entry.SystemJunctions
      }
      $_permissionWarnings = @(Invoke-ImportPermission @_permissionParameters)
      foreach ($_warning in $_permissionWarnings) {
        $null = $_warnings.Add($_warning)
        Write-Log -Message "$($_warning.Message) $($_warning.Path)" -Color Yellow
      }
      $_manifest.Warnings = @($_warnings.ToArray())
      Assert-ImportJunctionUnchanged -Before $_junctionsBefore -LogPrefix (Join-Path $_runDirectory "junctions-after-$_index")
      foreach ($_path in $_destinationInventory.Directories) {
        Assert-ImportPermission -Path $_path -SID $_profile.SID -RequireOwner -RequireInheritance
      }
      foreach ($_file in $_destinationInventory.Files) {
        Assert-ImportPermission -Path (Join-Path $_entry.Destination $_file.RelativePath) -SID $_profile.SID -RequireOwner
      }

      $_entry.Status = 'Verified'
      Add-OperationResult -Results $_results -Target $_entry.Destination -Source $_entry.Source -Action 'Import' -Status 'Completed' `
        -Changed $true -Detail 'SHA-256, lengths, owner, and Modify permissions verified.' -Property @{
        Files        = $_entry.Inventory.Files.Count
        RobocopyCode = $_entry.ExitCode
        RobocopyText = $_meaning
        CopyLog      = $_entry.CopyLog
      }
      Write-ImportAudit -Manifest $_manifest -Results $_results -Directory $_runDirectory
    }

    $_manifest.Status = 'Verified'
    Write-ImportAudit -Manifest $_manifest -Results $_results -Directory $_runDirectory

    if ($RemoveSource -and $PSCmdlet.ShouldProcess($_source, 'Delete only verified imported source files and empty selected directories')) {
      Assert-ImportProfileUnchanged -TargetProfile $_profile
      Write-OperationProgress -Context $_progress -Status 'Verifying files for source cleanup' -Force
      foreach ($_entry in $_plan) {
        Assert-ImportContent -Entry $_entry
      }

      foreach ($_entry in $_plan) {
        foreach ($_file in $_entry.Inventory.Files) {
          $_sourceFile = Join-Path $_entry.Source $_file.RelativePath
          $_targetFile = Join-Path $_entry.Destination $_file.RelativePath
          if (-not (Test-ImportPathWithin -Path $_sourceFile -Root $_source) -or
            -not (Test-ImportPathWithin -Path $_targetFile -Root $_profile.Path)) {
            throw 'Cleanup path is outside the validated source or target.'
          }

          Assert-ImportPath -Path $_sourceFile
          Assert-ImportPath -Path $_targetFile
          if ((Get-FileHash -LiteralPath $_sourceFile -Algorithm SHA256).Hash -ne $_file.SHA256 -or
            (Get-FileHash -LiteralPath $_targetFile -Algorithm SHA256).Hash -ne $_file.SHA256) {
            throw "Content changed before cleanup: $_sourceFile"
          }

          [IO.File]::Delete($_sourceFile)
          Add-OperationResult -Results $_results -Target $_sourceFile -Action 'Cleanup' -Status 'Completed' -Changed $true
        }

        foreach ($_directory in @($_entry.Inventory.Directories | Sort-Object Length -Descending)) {
          if (-not (Test-ImportPathWithin -Path $_directory -Root $_source) -or $_directory -eq $_source) {
            throw 'Cleanup directory is outside the selected staging subtree.'
          }

          Assert-ImportPath -Path $_directory
          if (@(Get-ChildItem -LiteralPath $_directory -Force).Count -eq 0) {
            [IO.Directory]::Delete($_directory, $false)
          }
        }
      }
    }

    $_status = 'Completed'
  }
  elseif ($_preview) {
    $_status = 'Preview'
  }
}
catch {
  $_failure = $_.Exception.Message
  $_status = 'Failed'
  Write-Log -Message "Profile import failed: $_failure" -Color Red
}
finally {
  Write-OperationProgress -Context $_progress -Completed
}

$_summary = @{
  Target       = $TargetUser
  Source       = $SourcePath
  Action       = 'ImportProfileData'
  Status       = $_status
  ErrorMessage = $_failure
  Property     = @{
    RunId        = $_runId
    ManifestPath = $_manifestPath
    StagingPath  = $_source
    Plan         = @($_plan.ToArray())
    Files        = @($_plan | ForEach-Object { $_.Inventory.Files }).Count
    Bytes        = [long](($_plan | ForEach-Object { $_.Inventory.Files } | Measure-Object -Property Length -Sum).Sum)
    Folders      = $_plan.Count
    WarningCount = $_warnings.Count
    Warnings     = @($_warnings.ToArray())
  }
}
Add-OperationResult -Results $_results @_summary

# A dry run writes a preview report only when -ReportDirectory was given, also when planning stopped on a failure.
if ($_preview -and $PSBoundParameters.ContainsKey('ReportDirectory') -and -not $_runDirectory) {
  try {
    $_previewRoot = Resolve-ImportPath -Path $ReportDirectory
    foreach ($_reserved in @($_source, $_profile.Path)) {
      if ($_reserved -and ((Test-ImportPathWithin -Path $_previewRoot -Root $_reserved) -or (Test-ImportPathWithin -Path $_reserved -Root $_previewRoot))) {
        throw 'The report directory must not overlap the staging or the target profile.'
      }
    }

    if ($null -eq $_manifest) {
      $_manifest = [ordered]@{
        SchemaVersion = 1
        RunId         = $_runId
        StartedAtUtc  = $_startedAt
        FinishedAtUtc = $null
        Actor         = $_actor
        Machine       = $env:COMPUTERNAME
        SourcePath    = $_source
        Target        = $_profile
        Status        = $null
        Error         = $null
        Plan          = @($_plan.ToArray())
        Warnings      = @($_warnings.ToArray())
      }
    }

    $_previewDirectory = Join-Path $_previewRoot $_runId
    Assert-ImportPath -Path $_previewDirectory
    Initialize-ImportReport -Path $_previewDirectory
    $_runDirectory = $_previewDirectory
    $_manifestPath = Join-Path $_runDirectory 'manifest.json'
    $_summaryResult = $_results | Where-Object Action -EQ 'ImportProfileData' | Select-Object -Last 1
    $_summaryResult.ManifestPath = $_manifestPath
  }
  catch {
    Write-Warning "Could not write the dry-run report: $($_.Exception.Message)"
  }
}

if ($_runDirectory) {
  try {
    $_manifest.Status = $_status
    $_manifest.Error = $_failure
    $_manifest.FinishedAtUtc = [DateTime]::UtcNow.ToString('o')
    Write-ImportAudit -Manifest $_manifest -Results $_results -Directory $_runDirectory
  }
  catch {
    $_failure = "Could not finalize the audit: $($_.Exception.Message)"
    $_status = 'Failed'
    $_summaryResult = $_results | Where-Object Action -EQ 'ImportProfileData' | Select-Object -Last 1
    $_summaryResult.Status = 'Failed'
    $_summaryResult.Error = $_failure
    Add-OperationResult -Results $_results -Target $_runDirectory -Action 'Audit' -Status 'Failed' -ErrorMessage $_failure
    Write-Log -Message $_failure -Color Red
  }
}

$_reportLabel = $_manifestPath
if (-not $_reportLabel) {
  $_reportLabel = 'none (no report is written before the import starts)'
  if ($_preview) {
    $_reportLabel = 'none (dry run: no report written)'
  }
}

Write-Log -Message "Profile import: $_status | Report: $_reportLabel | Staging: $_source" -Color Cyan
if ($PassThru -or $_preview) {
  $_results
}
if ($_failure) {
  exit 1
}
