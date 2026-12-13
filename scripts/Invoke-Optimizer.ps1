#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Orchestrates Windows configuration scripts according to a named profile.

.DESCRIPTION
  Single entry point for running winkit configuration scripts as a set.
  Rather than maintaining parallel launcher scripts per machine type, this
  orchestrator holds a manifest mapping profiles (Desktop / Server / DC /
  Minimal) to the ordered list of config scripts that profile should run.

  Execution is sequential. Machine configuration has implicit ordering and
  shared-resource contention (registry, AppX service, DISM, default-user
  hive mounting) that makes blanket parallelism unsafe. Each step is run
  in isolation so one failure does not abort the whole run unless -StopOnError
  is specified.

  Each profile lists the scripts it runs as paths relative to the scripts/
  directory; see the profile manifest near the top of this file.

.PARAMETER Profile
  Which configuration set to run. If omitted, the profile is auto-detected
  from the OS product type (workstation -> Desktop, server -> Server,
  domain controller -> DC).

.PARAMETER StopOnError
  Abort the entire run if any single step fails. Default is to log the
  failure, continue, and report a summary at the end.

.PARAMETER ListOnly
  Print the resolved script list for the selected profile and exit without
  running anything. Useful for verifying profile membership.

.PARAMETER DryRun
  Preview which scripts would run without executing them.

.PARAMETER PassThru
  Return structured operation results for each step.

.EXAMPLE
  PS> ./Invoke-Optimizer.ps1
  Auto-detects the profile and runs the appropriate set.

.EXAMPLE
  PS> ./Invoke-Optimizer.ps1 -Profile Desktop -DryRun
  Shows what the Desktop profile would run without making changes.

.EXAMPLE
  PS> ./Invoke-Optimizer.ps1 -Profile Desktop -ListOnly
  Lists the Desktop profile scripts in execution order and exits.

.LINK
  https://github.com/adnoctem/winkit

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $false)]
  [ValidateSet('Desktop', 'Server', 'DC', 'Minimal')]
  [string]
  $Profile,

  [Parameter(Mandatory = $false)]
  [switch]
  $StopOnError,

  [Parameter(Mandatory = $false)]
  [switch]
  $ListOnly,

  [Parameter(Mandatory = $false)]
  [switch]
  $DryRun,

  [Parameter(Mandatory = $false)]
  [switch]
  $PassThru,

  # Internal: set automatically on elevated re-launch. Not for direct use.
  [switch]
  $Elevated
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force

if ($env:WINKIT_LAUNCHER -in @('optimizer', 'server-optimizer')) {
  $logPath = Join-Path $env:LOCALAPPDATA "winkit\logs\$($env:WINKIT_LAUNCHER).log"
  $null = Start-Transcript -LiteralPath $logPath -Append -ErrorAction Stop
}


# -----------------------------------------------------------------------------

if (-not (Test-Elevation)) {
  Request-AdministratorPrivilege `
    -BoundParameters    $PSBoundParameters `
    -ArgumentList       $args `
    -IsElevatedRelaunch:$Elevated
}

if ($DryRun) {
  # Load the in-box modules this script calls before WhatIf is on. Loading one under WhatIf prints "What if"
  # lines, leaves its aliases undefined, and can break PowerShell 7's proxies for Windows PowerShell modules.
  Import-Module -Name CimCmdlets -ErrorAction SilentlyContinue
  $WhatIfPreference = $true
  Write-Log -Message "DRY RUN - no configuration scripts will be executed`n" -Color Yellow
}

# ---- Profile manifest --------------------------------------------------------
# Every script this launcher can run is listed here as a path relative to the
# scripts/ directory, so which file runs - and where it lives - is readable in
# one place without searching the tree. Adding a new config script means adding
# its relative path here under the right profiles, not editing launcher files.
#
# Paths are resolved verbatim against $PSScriptRoot; a script that moves must be
# updated here, which is deliberate. Resolving by base name alone would hide
# which file actually runs and would silently pick one of them if two scripts
# ever shared a name across folders.
$Common = @(
  'Privacy/Disable-DiagnosticTracking'
  'System/Configure-Updates'
)

$profileSets = @{
  Minimal = $Common
  Desktop = $Common + @(
    'Privacy/Disable-ContentDelivery'
    'Privacy/Set-AppPermissionDefaults'
    'Privacy/Configure-BrowserPolicies'
    'Privacy/Configure-Privacy'
    'Privacy/Configure-AI'
    'System/Configure-System'
    'Interface/Configure-StartMenu'
    'Interface/Configure-Taskbar'
    'Interface/Configure-Explorer'
    'Interface/Disable-GameDVR'
    'Interface/Disable-PointerAcceleration'
    'Software/Remove-Bloatware'
    'Software/Remove-OneDrive'
    'Interface/Set-TerminalExperienceDefaults'
  )
  Server  = $Common + @(
    'Privacy/Disable-ContentDelivery'
    'Privacy/Set-AppPermissionDefaults'
    'Privacy/Configure-BrowserPolicies'
    'System/Configure-System'
  )
  DC      = $Common
}

# ---- Profile resolution / auto-detection -------------------------------------
$_resolvedProfile = $Profile
if (-not $_resolvedProfile) {
  $_productType = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).ProductType
  $_resolvedProfile = switch ($_productType) {
    1 { 'Desktop' }
    2 { 'DC' }
    3 { 'Server' }
    default { 'Minimal' }
  }
  Write-Log -Message "Auto-detected profile '$_resolvedProfile' from OS ProductType $_productType." -Color Gray
}

$_scriptNames = $profileSets[$_resolvedProfile]
if (-not $_scriptNames -or $_scriptNames.Count -eq 0) {
  Write-Log -Message "Profile '$_resolvedProfile' has no scripts defined. Nothing to do." -Color Yellow
  exit 0
}

# ---- De-duplicate while preserving order -------------------------------------
$_seen = New-Object System.Collections.Generic.HashSet[string]
$_ordered = foreach ($_n in $_scriptNames) { if ($_seen.Add($_n)) { $_n } }

$_scriptsDir = $PSScriptRoot
$_resolved = New-Object System.Collections.ArrayList
foreach ($_relativePath in $_ordered) {
  $_path = Join-Path $_scriptsDir "$_relativePath.ps1"
  if (-not (Test-Path -LiteralPath $_path -PathType Leaf)) {
    Write-Log -Message "Script '$_relativePath' listed in profile '$_resolvedProfile' not found at $_path - skipping." -Color Yellow
    continue
  }
  [void]$_resolved.Add([PSCustomObject]@{
      Name = Split-Path -Path $_relativePath -Leaf
      Path = $_path
    })
}

if ($_resolved.Count -eq 0) {
  Write-Log -Message "No resolved scripts found for profile '$_resolvedProfile'. Nothing to do." -Color Yellow
  exit 0
}

# ---- List only ---------------------------------------------------------------
if ($ListOnly) {
  Write-Log -Message "Profile '$_resolvedProfile' runs these scripts in order:" -Color Cyan
  foreach ($_script in $_resolved) {
    Write-Log -Message "  - $($_script.Name)" -Color Gray
  }
  exit 0
}

# ---- Execution ---------------------------------------------------------------
$_results = New-Object System.Collections.ArrayList
$_stepNumber = 0

$progress = New-OperationProgress -Activity "Optimizer ($_resolvedProfile)" -Id 20
try {
  foreach ($_script in $_resolved) {
    $_stepNumber++
    $_label = "[$_stepNumber/$($_resolved.Count)] $($_script.Name)"

    Write-OperationProgress -Context $progress -Current $_stepNumber -Total $_resolved.Count -Status $_label -Force

    if ($DryRun) {
      Write-Log -Message "[DRY RUN] Would execute: $_label" -Color Yellow
      Add-OperationResult -Results $_results -Target $_script.Name -Source 'Optimizer' -Action 'Run' -Status 'Skipped' -Detail 'DryRun'
      continue
    }

    Write-Verbose $_label
    $_stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
      $_childParams = @{}
      foreach ($_key in $PSBoundParameters.Keys) {
        if ($_key -notin @('Profile', 'StopOnError', 'ListOnly', 'DryRun', 'PassThru')) {
          $_childParams[$_key] = $PSBoundParameters[$_key]
        }
      }
      if ($DryRun -and -not $_childParams.ContainsKey('WhatIf')) {
        $_childParams['WhatIf'] = $true
      }
      $_childParams['ErrorAction'] = 'Stop'

      $_childOutput = & $_script.Path @_childParams -PassThru
      if (-not $?) {
        throw "$($_script.Name) exited with code $LASTEXITCODE."
      }

      $_failures = @($_childOutput | Where-Object { $_.Status -eq 'Failed' })
      if ($_failures.Count -gt 0) {
        $_failedTargets = ($_failures | ForEach-Object { $_.Target }) -join ', '
        throw "$($_script.Name) reported $($_failures.Count) failed operation(s): $_failedTargets"
      }

      $_stopwatch.Stop()
      Add-OperationResult -Results $_results -Target $_script.Name -Source 'Optimizer' -Action 'Run' -Status 'Completed' -Detail "$($_script.Name) completed in $([math]::Round($_stopwatch.Elapsed.TotalSeconds, 1))s"
      Write-Verbose "Completed $_label in $([math]::Round($_stopwatch.Elapsed.TotalSeconds, 1))s."
    }
    catch {
      $_stopwatch.Stop()
      Add-OperationResult -Results $_results -Target $_script.Name -Source 'Optimizer' -Action 'Run' -Status 'Failed' -Detail $_.Exception.Message
      Write-Log -Message "    FAILED: $($_.Exception.Message)" -Color Red

      if ($StopOnError) {
        Write-Log -Message "Stopping - -StopOnError is set and step '$($_script.Name)' failed." -Color Red
        break
      }
    }
  }
}
finally {
  Write-OperationProgress -Context $progress -Completed
}

# ---- Summary -----------------------------------------------------------------
Write-Log -Message "`n=== Optimizer summary (profile: $_resolvedProfile) ===" -Color Cyan

$_failedCount = @($_results | Where-Object { $_.Status -eq 'Failed' }).Count
$_completedCount = @($_results | Where-Object { $_.Status -eq 'Completed' }).Count
$_skippedCount = @($_results | Where-Object { $_.Status -ne 'Completed' -and $_.Status -ne 'Failed' }).Count

if ($_failedCount -gt 0) {
  Write-Log -Message "`n$_completedCount succeeded | $_skippedCount skipped | $_failedCount failed" -Color Yellow
}
else {
  Write-Log -Message "`n$_completedCount succeeded | $_skippedCount skipped" -Color Green
}

$_operationLog = Write-OperationResultLog -Results $_results -ScriptName 'Invoke-Optimizer' -Name 'winkit'
if ($_operationLog) {
  Write-Log -Message "Operation log: $_operationLog" -Color Gray
}

if ($PassThru -or $DryRun) {
  $_results
}

if ($_failedCount -gt 0) {
  $global:LASTEXITCODE = 1
}
else {
  $global:LASTEXITCODE = 0
}
exit $LASTEXITCODE
