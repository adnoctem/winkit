#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.1' }

<#
.SYNOPSIS
  Moves files whose names match a regular expression.
.DESCRIPTION
  Searches a source directory for files whose file names match the supplied
  regular expression and moves those files into the destination directory.
  Existing destination files are skipped unless -Force is supplied.
.PARAMETER Source
  Directory to search for matching files.
.PARAMETER RegEx
  Regular expression matched against each file name.
.PARAMETER Destination
  Directory that receives matching files. It is created when missing.
.PARAMETER Recurse
  Search child directories below Source.
.PARAMETER Force
  Overwrite existing destination files.
.PARAMETER DryRun
  Preview matching moves.
.PARAMETER PassThru
  Return operation result objects for moved and skipped files.
.EXAMPLE
  PS> .\Move-FilesRegex.ps1 -Source C:\Users\Markus\Images -RegEx '^IMG_\d{4}_\d{2}\.(jpg|jpeg|png)$' -Destination D:\Storage\Images
.LINK
  https://github.com/adnoctem/winkit/scripts/Files/Move-FilesRegex.ps1
.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $true)]
  [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
  [string]
  $Source,

  [Parameter(Mandatory = $true)]
  [regex]
  $RegEx,

  [Parameter(Mandatory = $true)]
  [string]
  $Destination,

  [switch]
  $Recurse,

  [switch]
  $Force,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.1 -Force

# -----------------------------------------------------------------------------

if ($DryRun) {
  $WhatIfPreference = $true
}

$_results = New-Object System.Collections.ArrayList
$_sourcePath = (Resolve-Path -LiteralPath $Source).ProviderPath

if (-not (Test-Path -LiteralPath $Destination -PathType Container)) {
  if ($PSCmdlet.ShouldProcess($Destination, 'Create destination directory')) {
    $null = New-Item -Path $Destination -ItemType Directory -Force -ErrorAction Stop
  }
  elseif (-not $WhatIfPreference) {
    return
  }
}

$_destinationPath = if (Test-Path -LiteralPath $Destination -PathType Container) {
  (Resolve-Path -LiteralPath $Destination).ProviderPath
}
else {
  $Destination
}

$_files = @(Get-ChildItem -LiteralPath $_sourcePath -File -Recurse:$Recurse | Where-Object { $_.Name -match $RegEx })

if ($_files.Count -eq 0) {
  Write-Log -Message "No files in '$_sourcePath' matched '$RegEx'." -Color Yellow
}

foreach ($_file in $_files) {
  $_targetPath = Join-Path -Path $_destinationPath -ChildPath $_file.Name

  if ((Test-Path -LiteralPath $_targetPath) -and -not $Force) {
    Write-Log -Message "Skipping '$($_file.FullName)' because '$($_targetPath)' already exists." -Color Yellow
    Add-OperationResult -Results $_results -Target $_file.FullName -Source 'FileSystem' -Action 'Move' -Status 'Skipped' -Detail 'DestinationExists'
    continue
  }

  if ($PSCmdlet.ShouldProcess($_file.FullName, "Move to $_targetPath")) {
    try {
      Move-Item -LiteralPath $_file.FullName -Destination $_targetPath -Force:$Force -ErrorAction Stop
    }
    catch {
      Write-Log -Message "Failed to move '$($_file.FullName)': $($_.Exception.Message)" -Color Red
      Add-OperationResult -Results $_results -Target $_file.FullName -Source 'FileSystem' -Action 'Move' -Status 'Failed' -Detail $_.Exception.Message
      continue
    }
    Write-Verbose "Moved '$($_file.FullName)' -> '$_targetPath'."
    Add-OperationResult -Results $_results -Target $_file.FullName -Source 'FileSystem' -Action 'Move' -Status 'Moved' -Detail $_targetPath
  }
  else {
    Add-OperationResult -Results $_results -Target $_file.FullName -Source 'FileSystem' -Action 'Move' -Status 'Skipped' -Detail 'Not approved'
  }
}

$failures = @($_results | Where-Object Status -EQ 'Failed').Count
$moved = @($_results | Where-Object Status -EQ 'Moved').Count
Write-Log -Message "Matched $($_files.Count) files. Moved $moved. Failed $failures." -Color Cyan
if ($PassThru -or $DryRun) {
  $_results
}

if ($failures -gt 0) {
  exit 1
}
