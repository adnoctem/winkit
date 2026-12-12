#Requires -Version 5.1
<#
.SYNOPSIS
  Smoke-tests a built winkit ZIP in an authenticated Windows guest session.
.DESCRIPTION
  Checks the guest identity before copying files. Exercises the installed-layout
  launcher, SysPrep preview and apply, and a disposable registry value in the guest.
.PARAMETER Session
  Open administrator session to the test guest.
.PARAMETER ExpectedComputerName
  Guest computer name to verify before staging the archive.
.PARAMETER ArchivePath
  ZIP produced by winkit build.
.PARAMETER ModuleDirectory
  Optional staged AdNoctem.Substrate.PowerShell module folder for testing a local build.
.EXAMPLE
  ./tools/test-sandbox.ps1 -Session $sandboxSession -ExpectedComputerName DLTB99VMSB001 -ArchivePath ./build/winkit.zip
#>
[CmdletBinding()]
param (
  [Parameter(Mandatory = $true)]
  [System.Management.Automation.Runspaces.PSSession]
  $Session,

  [Parameter(Mandatory = $true)]
  [string]
  $ExpectedComputerName,

  [Parameter(Mandatory = $true)]
  [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
  [string]
  $ArchivePath,

  [string]
  $ModuleDirectory
)

$ErrorActionPreference = 'Stop'
$createStaging = {
  param($ExpectedName)
  if ($env:COMPUTERNAME -ne $ExpectedName) {
    throw "Expected $ExpectedName, connected to $env:COMPUTERNAME."
  }
  $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
  $principal = [Security.Principal.WindowsPrincipal]::new($identity)
  if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw 'The guest session needs an administrator token to exercise the installed launcher and SysPrep checks.'
  }
  $path = Join-Path $env:TEMP ("winkit-smoke-" + [guid]::NewGuid())
  (New-Item -Path $path -ItemType Directory -ErrorAction Stop).FullName
}

$directory = Invoke-Command -Session $Session -ArgumentList $ExpectedComputerName -ScriptBlock $createStaging
try {
  Copy-Item -LiteralPath $ArchivePath -Destination "$directory\winkit.zip" -ToSession $Session
  if ($ModuleDirectory) {
    Copy-Item -LiteralPath $ModuleDirectory -Destination "$directory\AdNoctem.Substrate.PowerShell" -Recurse -ToSession $Session
  }

  $runChecks = {
    param($Directory)
    $ErrorActionPreference = 'Stop'
    $checkGuest = {
      param($Directory)
      $ErrorActionPreference = 'Stop'
      $modulePath = $env:PSModulePath
      $localData = $env:LOCALAPPDATA
      $testKey = "HKCU:\Software\winkit-smoke-$([guid]::NewGuid())"
      try {
        $env:PSModulePath = "$Directory;$modulePath"
        $env:LOCALAPPDATA = $Directory
        Expand-Archive -LiteralPath "$Directory\winkit.zip" -DestinationPath $Directory
        $version = (Import-PowerShellDataFile "$Directory\requirements.psd1")['AdNoctem.Substrate.PowerShell']
        $module = Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion $version -PassThru

        $before = Test-Path 'Registry::HKEY_USERS\DefaultUser'
        $preview = & "$Directory\scripts\Interface\Configure-Appearance.ps1" -SysPrep -DryRun -PassThru
        if (-not $? -or -not $preview -or $before -ne (Test-Path 'Registry::HKEY_USERS\DefaultUser')) {
          throw 'SysPrep preview failed or changed the default hive mount.'
        }

        $launcher = Join-Path $Directory 'bin\optimizer.cmd'
        $output = 'Y' | cmd.exe /d /c "call `"$launcher`" Minimal -ListOnly" 2>&1
        if ($LASTEXITCODE -ne 0 -or ($output -join ' ') -notmatch "Profile 'Minimal'") {
          throw "The installed optimizer launcher failed its list-only check: $output"
        }

        $first = Set-RegistryValue -Path $testKey -Name Sample -Value 1 -Type DWord -Confirm:$false
        $second = Set-RegistryValue -Path $testKey -Name Sample -Value 1 -Type DWord -Confirm:$false
        if ($first.Status -ne 'Created' -or $second.Status -ne 'Unchanged') {
          throw "Unexpected registry results: $($first.Status), $($second.Status)."
        }
        if ($before) {
          throw 'The guest already has a DefaultUser hive mounted. A disposable hive needs that mount point.'
        }

        # Give this child process its own default-profile path, backed by the test key.
        $profileDirectory = Join-Path $Directory 'Users\Default'
        $null = New-Item -ItemType Directory -Path $profileDirectory
        $hivePath = Join-Path $profileDirectory 'NTUSER.DAT'
        $nativeKey = $testKey.Replace('HKCU:\', 'HKCU\')
        reg.exe save $nativeKey $hivePath | Out-Null
        if ($LASTEXITCODE -ne 0) {
          throw 'Could not create the disposable profile hive.'
        }

        $systemDrive = $env:SystemDrive
        try {
          $env:SystemDrive = $Directory
          $applied = @(& "$Directory\scripts\Interface\Configure-Appearance.ps1" -SysPrep -Confirm:$false -PassThru)
          if ($applied.Count -ne $preview.Count -or @($applied | Where-Object Status -ne 'Completed').Count) {
            throw 'Appearance settings did not verify while the disposable profile was mounted.'
          }
          if (Test-Path 'Registry::HKEY_USERS\DefaultUser') {
            throw 'SysPrep left the disposable profile mounted after applying settings.'
          }
        }
        finally {
          $env:SystemDrive = $systemDrive
        }

        $verifyName = 'winkitSmoke' + [guid]::NewGuid().ToString('N')
        $verifyPath = Mount-DefaultUserHive -MountName $verifyName -HivePath $hivePath -Confirm:$false
        if (-not $verifyPath) {
          throw 'Could not reopen the disposable profile for verification.'
        }
        try {
          $themePath = Join-Path $verifyPath 'Software\Microsoft\Windows\CurrentVersion\Themes\Personalize'
          if ((Get-ItemPropertyValue -LiteralPath $themePath -Name AppsUseLightTheme) -ne 0) {
            throw 'The expected theme setting was missing from the saved profile.'
          }
        }
        finally {
          Dismount-DefaultUserHive -MountName $verifyName -Confirm:$false
        }
        [pscustomobject]@{
          Guest     = $env:COMPUTERNAME
          Substrate = [string]$module.Version
          Launcher  = 'Passed'
          SysPrep   = 'Preview, apply, unload and persisted setting passed'
          Registry  = 'Repeated write passed'
        } | ConvertTo-Json -Compress
      }
      finally {
        if (Test-Path -LiteralPath $testKey) {
          Remove-Item -LiteralPath $testKey -Force -ErrorAction Stop
        }
        $env:PSModulePath = $modulePath
        $env:LOCALAPPDATA = $localData
      }
    }

    # The child process releases staged module assemblies before cleanup.
    $checkPath = Join-Path $Directory 'Check-Sandbox.ps1'
    Set-Content -LiteralPath $checkPath -Value $checkGuest.ToString() -Encoding UTF8
    $output = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $checkPath $Directory)
    if ($LASTEXITCODE -ne 0) {
      throw "Guest smoke checks failed with exit code $LASTEXITCODE. $($output -join ' ')"
    }
    $output[-1] | ConvertFrom-Json
  }
  Invoke-Command -Session $Session -ArgumentList $directory -ScriptBlock $runChecks
}
finally {
  $removeStaging = {
    param($Directory)
    $item = Get-Item -LiteralPath $Directory -ErrorAction Stop
    if ($item.Parent.FullName -eq [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') -and
      $item.Name -match '^winkit-smoke-[0-9a-f-]{36}$') {
      Remove-Item -LiteralPath $item.FullName -Recurse -Force -ErrorAction Stop
    }
  }
  Invoke-Command -Session $Session -ArgumentList $directory -ScriptBlock $removeStaging
}
