#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'AdNoctem.Substrate.PowerShell'; RequiredVersion = '0.5.3' }

<#
.SYNOPSIS
  Installs Exchange Server 2019 or Subscription Edition (Mailbox or Management Tools) on a
  domain-joined Windows Server via WinRM.

.DESCRIPTION
  Orchestrates Exchange Server installation over WinRM (Invoke-Command). This
  script runs AFTER Setup-ADController style promotion: the target must be
  domain-joined, and schema/AD preparation requires a functioning domain.

  Two genuinely different scopes are supported and selected explicitly via
  -Mode (mandatory, no default):

    Full            - /PrepareSchema + /PrepareAD + /PrepareDomain, then
                      /Mode:Install /Roles:Mailbox. The complete on-prem
                      Exchange server path, including the forest-wide schema
                      extension (effectively irreversible - gated behind the
                      explicit -ConfirmSchemaExtension switch).
    ManagementTools - Skips all preparation stages (they structurally cannot
                      run here) and installs /Mode:Install
                      /Roles:ManagementTools only, for recipient management
                      against Exchange Online.

  Phases:

    Validate - Domain membership, supported forest functional level, pending reboot, .NET version,
               media reachability, disk space, group-membership advisories,
               feature/installer inventory. Best-effort local validation: there
               is no equivalent of Test-ADDSForestInstallation for Exchange.
    Prepare  - Full mode only: the three Setup.exe preparation invocations in
               order (/PrepareSchema -> /PrepareAD -> /PrepareDomain). Each
               invocation is wrapped with a hard timeout and synthesized from
               exit code + ExchangeSetup.log tail.
    Install  - Windows feature install (versioned per Exchange CU), controlled
               reboot if required, prerequisite installers for the selected CU and role, then Setup.exe
               /Mode:Install. Setup.exe is re-runnable after failure - rely on
               its built-in resume behavior; do not manufacture state
               detection that the installer already provides.
    Verify   - Full mode checks services through WinRM and queries server and
               database state through the target's Exchange PowerShell endpoint.
               Run from a computer that can resolve the Mailbox server's domain
               DNS name and use Kerberos. ManagementTools checks the snap-in
               on the target through Windows PowerShell.

  Without -Phase every phase runs in order. -Phase runs only the named phase
  (intended for crash recovery); combine -Phase <name> -Finish to resume the
  remaining phases through the end of the run.

  The installer is never transferred over WinRM: -ExchangeMediaPath must point
  at an already-staged Setup.exe reachable from the target (SMB share or
  pre-mounted ISO). Prerequisite installers (small, a few MB) are downloaded
  by the orchestrator and pushed via Copy-Item -ToSession.

  The Hybrid Configuration Wizard is explicitly out of scope: this script does
  installation and AD preparation only, not hybrid mail-flow configuration.

  All human-facing progress goes to the console via Write-Log; the output
  stream is reserved for the phase envelopes. With -OutputPath, every envelope
  is additionally appended to that file as one JSON line (JSONL).

.PARAMETER Server
  Target server (static IP or name).

.PARAMETER Credential
  Domain account. Full preparation steps need Schema Admins and Enterprise
  Admins membership. If the account was just added to those groups, open a
  fresh session: Kerberos group memberships are baked into the logon ticket,
  and a session opened before the membership change will not reflect it.

.PARAMETER LocalPrepare
  Run the Full Prepare phase from an elevated domain sign-in on the preparation
  computer. The local WinRM session uses the signed-in operator's network token
  to contact AD. Mount the Exchange media on that computer.

.PARAMETER PrerequisitesOnly
  With -Phase Install -Mode Full -ExchangeVersion SE-CU1, install prerequisites
  remotely and stop before Setup. Restart if requested before local installation.

.PARAMETER ExtendServiceTimeout
  With -PrerequisitesOnly, temporarily raise the Mailbox server's system-wide
  ServicesPipeTimeout to 60000 ms if absent or lower. Restart when requested.
  Local Install restores the previous setting after the Setup attempt. Restart
  once Setup exits to apply the restored setting.

.PARAMETER LocalInstall
  Run only the SE CU1 Mailbox setup on the member server after staging
  prerequisites and completing Prepare. Use an elevated domain sign-in
  with Exchange installation rights and explicitly select -ExchangeVersion SE-CU1.
  Accepts the Exchange license with diagnostic data sharing off.
  Local SE CU1 Prepare and Install hold the operator's Windows profile open
  during each Setup invocation, including unattended launches.

.PARAMETER PreparationConfigurationName
  Existing WinRM endpoint on the target configured to run with the directory
  rights required by Exchange Setup. Applies only to remote Prepare.

.PARAMETER Mode
  Installation scope: Full (Mailbox role) or ManagementTools (Exchange
  Management Tools only, no prep stages).

.PARAMETER DomainName
  Fully qualified domain name of the domain, e.g. company.com.

.PARAMETER OrganizationName
  Exchange organization name, required for /PrepareAD and the Mailbox role
  install.

.PARAMETER ExchangeMediaPath
  Full path to Setup.exe as reachable from the target, e.g.
  D:\Exchange\Setup.exe or \\fileserver\share\Exchange\Setup.exe. Never
  transferred over WinRM.

.PARAMETER ExchangeVersion
  Exchange version/CU. Selects the versioned data table (Windows features,
  minimum .NET, license-acceptance flag, prerequisite installer sources).
  Select 2019-CU14 (the default) or SE-CU1. Stage the matching CU media on the target.
  Both profiles support the Windows Server 2012 R2 and 2016 forest functional levels.
  Validation stops if the member server's forest level is unsupported or cannot be read.
  SE-CU1 uses the x64 Visual C++ v14 runtime. Mailbox staging installs the
  Windows components and IIS URL Rewrite before Setup. UCMA is specific to CU14.
  For a licensed SE installation, use a CU1-or-later SE product key.

.PARAMETER Phase
  Run only the named phase. Defaults to running all phases in order.

.PARAMETER Finish
  Only meaningful together with -Phase: run the named phase, then continue
  through the remaining phases to the end of the run.

.PARAMETER ConfirmSchemaExtension
  Required to run /PrepareSchema. Schema extension is forest-wide and
  effectively irreversible; this switch is the explicit acknowledgment gate.

.PARAMETER OutputPath
  Optional file to append each phase envelope to as a JSON line.

.PARAMETER OperationTimeoutMinutes
  WinRM session operation timeout.

.PARAMETER SetupTimeoutMinutes
  Hard ceiling for each Setup.exe invocation. Treat "still running past the
  ceiling" as a condition to investigate, not as something that will finish.

.EXAMPLE
  PS> ./Initialize-ExchangeServer.ps1 -Server 192.0.2.11 -Credential $domainAdmin -Mode Full -DomainName company.com -OrganizationName 'AdNoctem' -ExchangeMediaPath '\\fileserver\media\Exchange2019CU14\Setup.exe' -ConfirmSchemaExtension
  Runs all four phases against a fresh domain-joined server, including the
  gated schema extension.

.EXAMPLE
  PS> ./Initialize-ExchangeServer.ps1 -Server 192.0.2.11 -Credential $domainAdmin -Mode ManagementTools -DomainName company.com -OrganizationName 'AdNoctem' -ExchangeMediaPath '\\fileserver\media\Exchange2019CU14\Setup.exe'
  Installs only the Exchange Management Tools; preparation stages are skipped
  structurally.

.EXAMPLE
  PS> ./Initialize-ExchangeServer.ps1 -Server 192.0.2.11 -Credential $domainAdmin -Mode Full -DomainName company.com -OrganizationName 'AdNoctem' -ExchangeMediaPath '\\fileserver\media\Exchange2019CU14\Setup.exe' -ConfirmSchemaExtension -Phase Install -Finish
  Resumes a crashed run at the Install phase and continues through Verify.

.EXAMPLE
  PS> ./Initialize-ExchangeServer.ps1 -LocalPrepare -ExchangeVersion SE-CU1 -DomainName winkit.test -OrganizationName WinkitLab -ExchangeMediaPath 'D:\Setup.exe' -ConfirmSchemaExtension
  Runs AD preparation from the signed-in domain administrator's elevated console.

.EXAMPLE
  PS> ./Initialize-ExchangeServer.ps1 -LocalInstall -ExchangeVersion SE-CU1 -DomainName corp.example.com -OrganizationName Contoso -ExchangeMediaPath 'D:\Setup.exe'
  Runs unattended Mailbox Setup under the signed-in domain identity after preparation and prerequisite staging.

.EXAMPLE
  PS> ./Initialize-ExchangeServer.ps1 -Server EX01 -Credential $domainAdmin -Mode Full -ExchangeVersion SE-CU1 -DomainName winkit.test -OrganizationName WinkitLab -ExchangeMediaPath 'D:\Setup.exe' -Phase Validate
  Checks the member server and staged Exchange SE CU1 media before forest preparation.

.LINK
  https://github.com/adnoctem/winkit

.NOTES
  Author: MVProwess <info@mvprowess.com>
  License: MIT
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Carriage-return progress lines require Write-Host for in-place console updates.')]

# Parameters consumed by the phase/helper functions below (which live in their
# own scopes) are intentionally referenced only from those functions; the
# unused-parameter rule cannot see function-scope usage and needs the
# per-parameter exemptions.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'Credential', Justification = 'Consumed by phase and helper functions.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'OrganizationName', Justification = 'Consumed by phase functions.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'ExchangeMediaPath', Justification = 'Consumed by phase and helper functions.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'ConfirmSchemaExtension', Justification = 'Consumed by the Prepare phase.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'PreparationConfigurationName', Justification = 'Consumed by the Prepare phase.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'OutputPath', Justification = 'Consumed by Write-PhaseEnvelope.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'OperationTimeoutMinutes', Justification = 'Consumed by New-TargetSession.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'SetupTimeoutMinutes', Justification = 'Consumed by Invoke-ExchangeSetupJob.')]

[CmdletBinding(SupportsShouldProcess = $true, DefaultParameterSetName = 'Remote')]
param (
  [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
  [string]
  $Server,

  [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
  [pscredential]
  $Credential,

  [Parameter(Mandatory = $true, ParameterSetName = 'LocalPrepare')]
  [switch]
  $LocalPrepare,

  [Parameter(Mandatory = $true, ParameterSetName = 'LocalInstall')]
  [switch]
  $LocalInstall,

  [Parameter(ParameterSetName = 'Remote')]
  [switch]
  $PrerequisitesOnly,

  [Parameter(ParameterSetName = 'Remote')]
  [switch]
  $ExtendServiceTimeout,

  [Parameter(ParameterSetName = 'Remote')]
  [ValidateNotNullOrEmpty()]
  [string]
  $PreparationConfigurationName,

  [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
  [ValidateSet('ManagementTools', 'Full')]
  [string]
  $Mode,

  [Parameter(Mandatory = $true)]
  [string]$DomainName,

  [Parameter(Mandatory = $true)]
  [string]$OrganizationName,

  [Parameter(Mandatory = $true)]
  [string]$ExchangeMediaPath,

  [Parameter(Mandatory = $false)]
  [ValidateSet('2019-CU14', 'SE-CU1')]
  [string]
  $ExchangeVersion = '2019-CU14',

  [Parameter(ParameterSetName = 'Remote')]
  [ValidateSet('Validate', 'Prepare', 'Install', 'Verify')]
  [string]
  $Phase,

  [Parameter(ParameterSetName = 'Remote')]
  [switch]
  $Finish,

  [Parameter(Mandatory = $false)]
  [switch]$ConfirmSchemaExtension,

  [Parameter(Mandatory = $false)]
  [string]$OutputPath,

  [Parameter(Mandatory = $false)]
  [int]$OperationTimeoutMinutes = 45,

  [Parameter(Mandatory = $false)]
  [int]$SetupTimeoutMinutes = 60
)

Import-Module AdNoctem.Substrate.PowerShell -RequiredVersion 0.5.3 -Force

# ---------------------------------------------------------------------------
# Versioned data table.
#
# Prerequisites drift across Exchange versions/CUs (Windows features, minimum
# .NET, license-acceptance flag, prerequisite installer sources). This table is
# the single place that data lives; review it deliberately when targeting a new
# CU instead of hardcoding values into the phase code.
# ---------------------------------------------------------------------------

function Get-ExchangePrerequisiteProfile {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('2019-CU14', 'SE-CU1')]
    [string]
    $Version,

    [Parameter(Mandatory = $true)]
    [ValidateSet('ManagementTools', 'Full')]
    [string]
    $Mode
  )

  $urlRewrite = 'https://download.microsoft.com/download/1/2/8/128E2E22-C1B9-44A4-BE2A-5859ED1D4592/rewrite_amd64_en-US.msi'
  $profileData = @{
    # https://learn.microsoft.com/en-us/exchange/plan-and-deploy/supportability-matrix#supported-active-directory-environments
    SupportedForestLevels  = @(6, 7)
    MinimumDotNetRelease   = 528040
    LicenseFlag            = '/IAcceptExchangeServerLicenseTerms_DiagnosticDataOFF'
    PrepareFeatures        = @()
    SetupWindowsComponents = $false
    RequiresUcma           = $false
    Roles                  = @{
      ManagementTools = 'ManagementTools'
      Full            = 'Mailbox'
    }
  }

  if ($Version -eq '2019-CU14') {
    $profileData.RequiresUcma = $Mode -eq 'Full'
    $profileData.WindowsFeatures = @(
      'Server-Media-Foundation',
      'NET-Framework-45-Features',
      'RPC-over-HTTP-proxy',
      'RSAT-Clustering',
      'RSAT-Clustering-CmdInterface',
      'RSAT-Clustering-Mgmt',
      'RSAT-Clustering-PowerShell',
      'WAS-Process-Model',
      'Web-Asp-Net45',
      'Web-Basic-Auth',
      'Web-Client-Auth',
      'Web-Digest-Auth',
      'Web-Dir-Browsing',
      'Web-Dyn-Compression',
      'Web-Http-Errors',
      'Web-Http-Logging',
      'Web-Http-Redirect',
      'Web-Http-Tracing',
      'Web-ISAPI-Ext',
      'Web-ISAPI-Filter',
      'Web-Metabase',
      'Web-Mgmt-Console',
      'Web-Mgmt-Service',
      'Web-Net-Ext45',
      'Web-Request-Monitor',
      'Web-Server',
      'Web-Stat-Compression',
      'Web-Static-Content',
      'Web-Windows-Auth',
      'Web-WMI',
      'Windows-Identity-Foundation',
      'RSAT-ADDS'
    )
    $profileData.PrereqInstallers = @{
      VCRedist2012x64 = 'https://download.microsoft.com/download/1/6/B/16B06F60-3B20-4FF2-B699-5E9B7962F9AE/VSU_4/vcredist_x64.exe'
      VCRedist2013x64 = 'https://aka.ms/highdpimfc2013x64enu'
      UrlRewrite      = $urlRewrite
    }
    return $profileData
  }

  # https://learn.microsoft.com/en-us/exchange/plan-and-deploy/prerequisites
  $profileData.PrereqInstallers = @{
    VCRedistV14x64 = 'https://aka.ms/vc14/vc_redist.x64.exe'
  }
  if ($Mode -eq 'Full') {
    $profileData.PrepareFeatures = @('RSAT-ADDS')
    # Install the Mailbox components before Setup checks for pending restarts.
    # Keep /InstallWindowsComponents as a fallback for media-specific requirements.
    $profileData.WindowsFeatures = @(
      'NET-Framework-45-Core'
      'NET-Framework-45-ASPNET'
      'NET-WCF-HTTP-Activation45'
      'NET-WCF-Pipe-Activation45'
      'NET-WCF-TCP-Activation45'
      'NET-WCF-TCP-PortSharing45'
      'RPC-over-HTTP-Proxy'
      'RSAT-ADDS'
      'RSAT-Clustering'
      'RSAT-Clustering-CmdInterface'
      'RSAT-Clustering-PowerShell'
      'Server-Media-Foundation'
      'WAS-Process-Model'
      'Web-Asp-Net45'
      'Web-Basic-Auth'
      'Web-Client-Auth'
      'Web-Digest-Auth'
      'Web-Dir-Browsing'
      'Web-Dyn-Compression'
      'Web-Http-Errors'
      'Web-Http-Logging'
      'Web-Http-Redirect'
      'Web-Http-Tracing'
      'Web-ISAPI-Ext'
      'Web-ISAPI-Filter'
      'Web-Metabase'
      'Web-Mgmt-Service'
      'Web-Net-Ext45'
      'Web-Request-Monitor'
      'Web-Server'
      'Web-Stat-Compression'
      'Web-Static-Content'
      'Web-Windows-Auth'
      'Web-WMI'
    )
    $profileData.DesktopFeatures = @(
      'RSAT-Clustering-Mgmt'
      'Web-Mgmt-Console'
      'Windows-Identity-Foundation'
    )
    $profileData.PrereqInstallers.UrlRewrite = $urlRewrite
    $profileData.SetupWindowsComponents = $true
  }
  else {
    $profileData.WindowsFeatures = @('Web-Mgmt-Console', 'Web-Metabase')
  }
  return $profileData
}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

function Write-PhaseEnvelope {
  <#
    Emits one phase result envelope on the output stream and optionally appends
    it to the -OutputPath file as a single JSON line. This is the only thing
    that writes to the success stream: everything else uses Write-Log.
  #>
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    [Parameter(Mandatory = $true)]
    [string]$PhaseName,

    [Parameter(Mandatory = $true)]
    [bool]$Success,

    [Parameter(Mandatory = $true)]
    [string]$StartedAt,

    [Parameter(Mandatory = $true)]
    [string]$CompletedAt,

    [bool]$RebootRequired = $false,

    [System.Collections.ArrayList]$Diagnostics,

    [string]$ErrorText
  )

  $envelope = [pscustomobject][ordered]@{
    phase           = $PhaseName
    success         = $Success
    server          = $Server
    domainName      = $DomainName
    mode            = $Mode
    exchangeVersion = $ExchangeVersion
    startedAt       = $StartedAt
    completedAt     = $CompletedAt
    rebootRequired  = $RebootRequired
    diagnostics     = @($Diagnostics)
    error           = $ErrorText
  }

  $json = $envelope | ConvertTo-Json -Depth 6 -Compress
  if ($OutputPath) {
    Add-Content -LiteralPath $OutputPath -Value $json -Encoding UTF8
  }

  $envelope
}

function Get-RedactedError {
  <#
    Returns a scrubbed exception message: the domain password is the one
    secret this script holds in plaintext-capable form, and if it ever appears
    in an error string it is replaced before anything is logged or emitted.
  #>
  [CmdletBinding()]
  param(
    [Parameter(Mandatory = $true)]
    [System.Management.Automation.ErrorRecord]$ErrorRecord
  )

  $message = $ErrorRecord.Exception.Message
  $secret = $null
  try {
    $secret = $Credential.GetNetworkCredential().Password
  }
  catch {
    $secret = $null
  }

  if ($secret -and $message -and $message.Contains($secret)) {
    $message = $message.Replace($secret, '<redacted>')
  }

  if (-not $message) {
    $message = 'Unknown error (no message available).'
  }

  $message
}

function New-TargetSession {
  <#
    Creates a WinRM session with an explicit, generous operation timeout.
    Returns $null (after recording a diagnostic) when the connection fails.
  #>
  [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Session management only; New/Remove-PSSession do not warrant ShouldProcess gating.')]
  [CmdletBinding()]
  param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Remote')]
    [pscredential]
    $SessionCredential,

    [Parameter(ParameterSetName = 'Remote')]
    [string]
    $ConfigurationName,

    [Parameter(Mandatory = $true, ParameterSetName = 'Loopback')]
    [switch]
    $Loopback,

    [System.Collections.ArrayList]$Diagnostics
  )

  $sessionOption = New-PSSessionOption -OperationTimeout ([int]($OperationTimeoutMinutes * 60000)) -IdleTimeout ([int]($OperationTimeoutMinutes * 60000))
  $session = $null

  try {
    if ($Loopback) {
      $session = New-PSSession -ComputerName localhost -EnableNetworkAccess -SessionOption $sessionOption -ErrorAction Stop
    }
    else {
      $connection = @{
        ComputerName  = $Server
        Credential    = $SessionCredential
        SessionOption = $sessionOption
        ErrorAction   = 'Stop'
      }
      if ($ConfigurationName) {
        $connection.ConfigurationName = $ConfigurationName
      }
      $session = New-PSSession @connection
    }
  }
  catch {
    if ($null -ne $Diagnostics) {
      Add-OperationResult -Results $Diagnostics -Target $Server -Source 'WinRM' -Action 'Connect' -Status 'Failed' -Detail (Get-RedactedError $_)
    }
    return $null
  }

  if ($null -ne $Diagnostics) {
    $mechanism = $session.Runspace.ConnectionInfo.AuthenticationMechanism
    Add-OperationResult -Results $Diagnostics -Target $Server -Source 'WinRM' -Action 'Connect' -Status 'Completed' -Detail "Session established (auth: $mechanism)."
  }

  $session
}

function Get-TargetRebootBlocker {
  <#
    Returns a blocker when the target needs a reboot or its status is unavailable before a
    state-changing step.
  #>
  [CmdletBinding()]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [System.Collections.ArrayList]$Diagnostics
  )

  $pendingScript = {
    $indicators = @()

    if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending' -ErrorAction Stop) {
      $indicators += 'CBS RebootPending'
    }
    $cbs = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing' -ErrorAction SilentlyContinue
    if ($cbs -and (($cbs.PSObject.Properties.Name -contains 'RebootInProgress') -or ($cbs.PSObject.Properties.Name -contains 'PackagesPending'))) {
      $indicators += 'CBS servicing state'
    }
    $sessionManagerPath = 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager'
    if (Test-Path -LiteralPath (Join-Path -Path $sessionManagerPath -ChildPath 'PendingFileRenameOperations')) {
      $indicators += 'PendingFileRenameOperations'
    }
    if (Test-Path -LiteralPath (Join-Path -Path $sessionManagerPath -ChildPath 'PendingFileRenameOperations2')) {
      $indicators += 'PendingFileRenameOperations2'
    }
    $runOnce = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\RunOnce' -ErrorAction SilentlyContinue
    if ($runOnce -and ($runOnce.PSObject.Properties.Name -contains 'DVDRebootSignal')) {
      $indicators += 'DVDRebootSignal'
    }
    $netlogon = Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Services\Netlogon' -ErrorAction SilentlyContinue
    if ($netlogon -and (($netlogon.PSObject.Properties.Name -contains 'JoinDomain') -or ($netlogon.PSObject.Properties.Name -contains 'AvoidSpnSet'))) {
      $indicators += 'Netlogon join'
    }
    $autoUpdate = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update' -ErrorAction SilentlyContinue
    if ($autoUpdate -and (($autoUpdate.PSObject.Properties.Name -contains 'RebootRequired') -or ($autoUpdate.PSObject.Properties.Name -contains 'PostRebootReporting'))) {
      $indicators += 'Windows Update'
    }
    try {
      $ccm = Get-CimInstance -Namespace 'root\ccm\clientsdk' -ClassName CCM_ClientUtilities -ErrorAction SilentlyContinue
      if ($ccm -and [bool]($ccm.DetermineIfRebootPending()).RebootPending) {
        $indicators += 'SCCM/MECM client'
      }
    }
    catch {
      $ccm = $null
    }
    $computerNameKey = 'HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName'
    $activeName = (Get-ItemProperty "$computerNameKey\ActiveComputerName" -ErrorAction SilentlyContinue).ComputerName
    $configuredName = (Get-ItemProperty "$computerNameKey\ComputerName" -ErrorAction SilentlyContinue).ComputerName
    if ($activeName -and $configuredName -and ($activeName -ne $configuredName)) {
      $indicators += 'Computer rename'
    }
    $computerSystem = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction SilentlyContinue
    if ($computerSystem -and $computerSystem.PendingSystemReboot) {
      $indicators += 'CIM PendingSystemReboot'
    }

    [pscustomobject]@{
      PendingReboot = ($indicators.Count -gt 0)
      Indicators    = $indicators
    }
  }

  try {
    $result = Invoke-Command -Session $Session -ScriptBlock $pendingScript -ErrorAction Stop
    if ($result.PendingReboot -isnot [bool]) {
      throw 'The target returned no reboot status.'
    }
  }
  catch {
    $detail = "Could not verify the target reboot status. $(Get-RedactedError $_)"
    if ($null -ne $Diagnostics) {
      Add-OperationResult -Results $Diagnostics -Target $Server -Source 'PendingReboot' -Action 'Check' -Status 'Failed' -Detail $detail
    }
    return [pscustomobject]@{
      RebootRequired = $false
      Detail         = $detail
    }
  }

  if ($result.PendingReboot) {
    $detail = "Windows has a pending reboot on '$Server' ($($result.Indicators -join ', ')). Restart the target and rerun the phase."
    if ($null -ne $Diagnostics) {
      Add-OperationResult -Results $Diagnostics -Target $Server -Source 'PendingReboot' -Action 'Check' -Status 'Failed' -Detail $detail
    }
    return [pscustomobject]@{
      RebootRequired = $true
      Detail         = $detail
    }
  }

  if ($null -ne $Diagnostics) {
    Add-OperationResult -Results $Diagnostics -Target $Server -Source 'PendingReboot' -Action 'Check' -Status 'Completed' -Detail 'No pending reboot detected.'
  }
}

function Test-MediaReachable {
  <#
    Confirms the staged Setup.exe path is visible from the target. The
    installer itself is never pushed through WinRM.
  #>
  [CmdletBinding()]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [System.Collections.ArrayList]$Diagnostics
  )

  $mediaCheckScript = {
    param($path)
    Test-Path -LiteralPath $path -PathType Leaf
  }

  $exists = $false
  try {
    $exists = Invoke-Command -Session $Session -ArgumentList $ExchangeMediaPath -ScriptBlock $mediaCheckScript -ErrorAction Stop
  }
  catch {
    if ($null -ne $Diagnostics) {
      Add-OperationResult -Results $Diagnostics -Target $ExchangeMediaPath -Source 'Media' -Action 'Check' -Status 'Failed' -Detail (Get-RedactedError $_)
    }
    return $false
  }

  if ($null -ne $Diagnostics) {
    Add-OperationResult -Results $Diagnostics -Target $ExchangeMediaPath -Source 'Media' -Action 'Check' -Status $(if ($exists) { 'Completed' } else { 'Failed' }) -Detail $(if ($exists) { 'Media reachable from target.' } else { 'Media path not reachable from target.' })
  }

  $exists
}

function Open-ExchangeSetupProfile {
  # Hold our own reference even when WinRM has already loaded this user's hive.
  # Setup can restart WinRM while native components are still using HKCU.
  if (-not ('Winkit.Exchange.SetupProfile' -as [type])) {
    Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Security.Principal;

namespace Winkit.Exchange
{
    public sealed class SetupProfile : IDisposable
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct ProfileInfo
        {
            public int Size;
            public int Flags;
            public string UserName;
            public string ProfilePath;
            public string DefaultPath;
            public string ServerName;
            public string PolicyPath;
            public IntPtr Handle;
        }

        [DllImport("userenv.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool LoadUserProfile(IntPtr token, ref ProfileInfo profile);

        [DllImport("userenv.dll", SetLastError = true)]
        private static extern bool UnloadUserProfile(IntPtr token, IntPtr profile);

        private readonly WindowsIdentity identity;
        private IntPtr handle;

        public SetupProfile()
        {
            identity = WindowsIdentity.GetCurrent();
            try
            {
                var info = new ProfileInfo
                {
                    Size = Marshal.SizeOf(typeof(ProfileInfo)),
                    Flags = 1, // PI_NOUI
                    UserName = Environment.UserName
                };
                if (!LoadUserProfile(identity.Token, ref info))
                    throw new Win32Exception(Marshal.GetLastWin32Error());

                handle = info.Handle;
            }
            catch
            {
                identity.Dispose();
                throw;
            }
        }

        public void Dispose()
        {
            if (handle == IntPtr.Zero)
                return;

            try
            {
                if (!UnloadUserProfile(identity.Token, handle))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
            }
            finally
            {
                handle = IntPtr.Zero;
                identity.Dispose();
            }
        }
    }
}
'@
  }

  [Winkit.Exchange.SetupProfile]::new()
}

function Invoke-SetupExeStep {
  <#
    Runs one Setup.exe invocation with a polling deadline and synthesizes
    the result from exit code plus the ExchangeSetup.log tail. Setup.exe is a
    native installer, not a cmdlet: the log is the actual source of truth for
    anything beyond bare success/failure.
  #>
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [Parameter(Mandatory = $true)]
    [string]$SetupExe,

    [Parameter(Mandatory = $true)]
    [string[]]$Arguments,

    [Parameter(Mandatory = $true)]
    [string]$StepName,

    [switch]
    $RunLocally,

    [Parameter(Mandatory = $true)]
    [System.Collections.ArrayList]$Diagnostics
  )

  if (-not $PSCmdlet.ShouldProcess($Server, "Run Exchange Setup: $StepName")) {
    Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status 'Skipped' -Detail 'WhatIf - Setup.exe invocation skipped.'
    return [pscustomobject]@{ Success = $true; ExitCode = $null; LogExcerpt = '' }
  }

  $profileScope = $null
  try {
    if ($ExchangeVersion -eq 'SE-CU1' -and ($LocalPrepare -or $LocalInstall)) {
      $profileScope = Open-ExchangeSetupProfile
      Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'SetupProfile' -Action 'Load' -Status 'Completed' -Detail 'Holding the current Windows profile during Setup.'
    }

    $job = @{
      Session     = $Session
      SetupExe    = $SetupExe
      Arguments   = $Arguments
      StepName    = $StepName
      RunLocally  = $RunLocally
      Diagnostics = $Diagnostics
    }
    Invoke-ExchangeSetupJob @job
  }
  catch {
    $detail = Get-RedactedError $_
    Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status 'Failed' -Detail $detail
    [pscustomobject]@{
      Success    = $false
      ExitCode   = $null
      LogExcerpt = ''
    }
  }
  finally {
    if ($profileScope) {
      try {
        $profileScope.Dispose()
      }
      catch {
        $detail = "Could not release the operator profile. $(Get-RedactedError $_)"
        Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'SetupProfile' -Action 'Unload' -Status 'Failed' -Detail $detail
        Write-Log -Message $detail -Color Yellow
      }
    }
  }
}

function Invoke-ExchangeSetupJob {
  param(
    $Session,

    [string]
    $SetupExe,

    [string[]]
    $Arguments,

    [string]
    $StepName,

    [switch]
    $RunLocally,

    [System.Collections.ArrayList]
    $Diagnostics
  )

  # Keep the job and all its probes in the same session. Local Mailbox Setup
  # inherits the domain sign-in and can authenticate directly to AD.
  $jobTarget = @{}
  if (-not $RunLocally) {
    $jobTarget.Session = $Session
  }

  $setupJobScript = {
    param($setupPath, $setupArgs)
    $inner = {
      param($path, $argsList)
      # Start-Job uses its child process's stdout for the PowerShell remoting protocol.
      $stdout = $null
      $stderr = $null
      try {
        $stdout = [IO.Path]::GetTempFileName()
        $stderr = [IO.Path]::GetTempFileName()
        $launch = @{
          FilePath               = $path
          ArgumentList           = $argsList
          RedirectStandardOutput = $stdout
          RedirectStandardError  = $stderr
          NoNewWindow            = $true
          Wait                   = $true
          PassThru               = $true
          ErrorAction            = 'Stop'
        }
        $process = Start-Process @launch

        $logPath = Join-Path -Path "$env:SystemDrive\ExchangeSetupLogs" -ChildPath 'ExchangeSetup.log'
        $logTail = if (Test-Path -LiteralPath $logPath) { Get-Content -LiteralPath $logPath -Tail 25 }
        [pscustomobject]@{
          ExitCode = $process.ExitCode
          LogTail  = $logTail
          Stdout   = @(Get-Content -LiteralPath $stdout -Tail 10)
          Stderr   = @(Get-Content -LiteralPath $stderr -Tail 10)
        }
      }
      finally {
        foreach ($file in @($stdout, $stderr)) {
          if ($file) {
            Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
          }
        }
      }
    }
    $job = Start-Job -ScriptBlock $inner -ArgumentList $setupPath, $setupArgs
    $job.Id
  }

  $setupJobId = $null
  try {
    $setupJobId = Invoke-Command @jobTarget -ArgumentList $SetupExe, $Arguments -ScriptBlock $setupJobScript -ErrorAction Stop
  }
  catch {
    Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status 'Failed' -Detail (Get-RedactedError $_)
    return [pscustomobject]@{ Success = $false; ExitCode = $null; LogExcerpt = '' }
  }

  $setupJobStateScript = {
    param($id)
    $job = Get-Job -Id $id -ErrorAction SilentlyContinue
    if ($job) { $job.State } else { 'Missing' }
  }

  $pollStartedAt = Get-Date
  $pollDeadline = $pollStartedAt.AddMinutes($SetupTimeoutMinutes)
  $setupJobState = 'Running'
  $setupTimedOut = $false
  while ($setupJobState -notin @('Completed', 'Failed', 'Missing')) {
    try {
      $setupJobState = Invoke-Command @jobTarget -ArgumentList $setupJobId -ScriptBlock $setupJobStateScript -ErrorAction Stop
    }
    catch {
      $setupJobState = 'Missing'
    }
    $elapsedTime = (Get-Date) - $pollStartedAt
    $elapsedSeconds = [int]$elapsedTime.TotalSeconds
    $setupPct = [int][math]::Min(($elapsedSeconds / ($SetupTimeoutMinutes * 60)) * 100, 100)
    Write-Progress -Activity "Exchange Setup: $StepName" -Status "elapsed: $elapsedSeconds s / $SetupTimeoutMinutes min, job state: $setupJobState" -PercentComplete $setupPct
    if ((Get-Date) -gt $pollDeadline) {
      $setupTimedOut = $true
      break
    }
    if ($setupJobState -notin @('Completed', 'Failed', 'Missing')) {
      Start-Sleep -Seconds 15
    }
  }
  Write-Progress -Activity "Exchange Setup: $StepName" -Completed

  if ($setupTimedOut -or $setupJobState -eq 'Missing') {
    Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status 'Unknown' -Detail "Setup.exe still running past the $SetupTimeoutMinutes minute ceiling (job state: $setupJobState). Do not re-run blindly - check the log for progress first."
    return [pscustomobject]@{ Success = $false; ExitCode = $null; LogExcerpt = '' }
  }

  # Harvest the job result (best effort; Receive-Job re-throws remote errors).
  $harvestJobScript = {
    param($id)
    $job = Get-Job -Id $id -ErrorAction SilentlyContinue
    if (-not $job) {
      return $null
    }
    try {
      Receive-Job -Id $id -ErrorAction Stop
    }
    finally {
      Remove-Job -Id $id -Force -ErrorAction SilentlyContinue
    }
  }

  $result = $null
  try {
    $result = Invoke-Command @jobTarget -ArgumentList $setupJobId -ScriptBlock $harvestJobScript -ErrorAction Stop
  }
  catch {
    Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status 'Failed' -Detail "Could not harvest the Setup.exe result from the job: $(Get-RedactedError $_)"
    return [pscustomobject]@{ Success = $false; ExitCode = $null; LogExcerpt = '' }
  }

  if (-not $result) {
    Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status 'Failed' -Detail 'Setup.exe job produced no result object - treat as failure and review the log.'
    return [pscustomobject]@{ Success = $false; ExitCode = $null; LogExcerpt = '' }
  }

  $excerpt = if ($result.LogTail) { ($result.LogTail -join "`n") } else { '(no ExchangeSetup.log content yet)' }
  if ($result.Stdout) {
    $excerpt += "`nSetup stdout:`n" + ($result.Stdout -join "`n")
  }
  if ($result.Stderr) {
    $excerpt += "`nSetup stderr:`n" + ($result.Stderr -join "`n")
  }

  $bannerFound = [bool](@($result.Stdout) -match 'Exchange Server setup operation completed successfully')
  if (-not $bannerFound) {
    $bannerFound = [bool]($result.LogTail -match 'Exchange Server setup operation completed successfully')
  }
  $success = ($result.ExitCode -eq 0 -and $bannerFound)
  Add-OperationResult -Results $Diagnostics -Target $StepName -Source 'ExchangeSetup' -Action 'Invoke' -Status $(if ($success) { 'Completed' } else { 'Failed' }) -Detail "exit code: $($result.ExitCode), completion banner found: $bannerFound" -Property @{ LogExcerpt = $excerpt }

  [pscustomobject]@{ Success = $success; ExitCode = $result.ExitCode; LogExcerpt = $excerpt }
}

function Get-TargetExchangeFeature {
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [Parameter(Mandatory = $true)]
    $Profile
  )

  if ($Profile.DesktopFeatures) {
    $readType = {
      Get-ItemPropertyValue -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -Name InstallationType -ErrorAction Stop
    }
    $type = Invoke-Command -Session $Session -ScriptBlock $readType -ErrorAction Stop
    if ($type -notin 'Server', 'Server Core') {
      throw "Cannot select Exchange Mailbox prerequisites for installation type '$type'."
    }
    if ($type -eq 'Server') {
      return $Profile.WindowsFeatures + $Profile.DesktopFeatures
    }
  }
  $Profile.WindowsFeatures
}

function Install-ExchangeFeature {
  <#
    Installs the Windows features declared for the selected Exchange CU,
    idempotently (missing features only).
  #>
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [Parameter(Mandatory = $true)]
    [string[]]$Features,

    [Parameter(Mandatory = $true)]
    [System.Collections.ArrayList]$Diagnostics
  )

  $featureJobScript = {
    param(
      [string[]]
      $featureNames
    )

    $inner = {
      param(
        [string[]]
        $names
      )

      $ConfirmPreference = 'None'
      $missing = @(Get-WindowsFeature -Name $names -ErrorAction Stop | Where-Object { -not $_.Installed })
      $rebootRequired = $false
      if ($missing.Count -gt 0) {
        $installResult = Install-WindowsFeature -Name $missing.Name -Confirm:$false -ErrorAction Stop
        if (-not $installResult.Success) {
          throw "Windows feature installation failed with $($installResult.ExitCode)."
        }

        # Servicing can request a restart even when Server Manager reports No.
        $pending = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending'
        $rebootRequired = $installResult.RestartNeeded -eq 'Yes' -or (Test-Path -LiteralPath $pending -ErrorAction Stop)
      }
      $installed = @(Get-WindowsFeature -Name $names -ErrorAction Stop | Where-Object Installed | ForEach-Object Name)
      $stillMissing = @($names | Where-Object { $_ -notin $installed })
      [pscustomobject]@{
        RebootRequired = $rebootRequired
        StillMissing   = $stillMissing
      }
    }
    $job = Start-Job -ScriptBlock $inner -ArgumentList (, $featureNames)
    $job.Id
  }

  $featureJobId = $null
  try {
    $featureJobId = Invoke-Command -Session $Session -ArgumentList (, $Features) -ScriptBlock $featureJobScript -ErrorAction Stop
  }
  catch {
    Add-OperationResult -Results $Diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail (Get-RedactedError $_)
    return [pscustomobject]@{ Success = $false; RebootRequired = $false }
  }

  $featureJobStateScript = {
    param($id)
    $job = Get-Job -Id $id -ErrorAction SilentlyContinue
    if ($job) { $job.State } else { 'Missing' }
  }

  $featurePollStartedAt = Get-Date
  $featurePollDeadline = $featurePollStartedAt.AddMinutes($OperationTimeoutMinutes)
  $featureJobState = 'Running'
  $featureTimedOut = $false
  while ($featureJobState -notin @('Completed', 'Failed', 'Missing')) {
    try {
      $featureJobState = Invoke-Command -Session $Session -ArgumentList $featureJobId -ScriptBlock $featureJobStateScript -ErrorAction Stop
    }
    catch {
      $featureJobState = 'Missing'
    }
    $elapsedTime = (Get-Date) - $featurePollStartedAt
    $elapsedSeconds = [int]$elapsedTime.TotalSeconds
    $featurePct = [int][math]::Min(($elapsedSeconds / ($OperationTimeoutMinutes * 60)) * 100, 100)
    Write-Progress -Activity 'Installing Exchange prerequisites (Windows features)' -Status "elapsed: $elapsedSeconds s / $OperationTimeoutMinutes min, job state: $featureJobState" -PercentComplete $featurePct
    if ((Get-Date) -gt $featurePollDeadline) {
      $featureTimedOut = $true
      break
    }
    Start-Sleep -Seconds 15
  }
  Write-Progress -Activity 'Installing Exchange prerequisites (Windows features)' -Completed

  if ($featureTimedOut -or $featureJobState -eq 'Missing') {
    Add-OperationResult -Results $Diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Unknown' -Detail "Feature install still running past the $OperationTimeoutMinutes minute ceiling (job state: $featureJobState)."
    return [pscustomobject]@{ Success = $false; RebootRequired = $false }
  }

  $featureHarvestScript = {
    param($id)
    $job = Get-Job -Id $id -ErrorAction SilentlyContinue
    if (-not $job) {
      return $null
    }
    $output = @()
    try {
      $output = @(Receive-Job -Id $id -ErrorAction Stop)
    }
    catch {
      $output = @()
    }
    Remove-Job -Id $id -Force -ErrorAction SilentlyContinue
    if ($output.Count -gt 0) { $output[0] } else { $null }
  }

  $result = $null
  try {
    $result = Invoke-Command -Session $Session -ArgumentList $featureJobId -ScriptBlock $featureHarvestScript -ErrorAction Stop
  }
  catch {
    Add-OperationResult -Results $Diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail "Could not harvest the feature install result: $(Get-RedactedError $_)"
    return [pscustomobject]@{ Success = $false; RebootRequired = $false }
  }

  if (-not $result) {
    Add-OperationResult -Results $Diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail 'Feature install job produced no result object.'
    return [pscustomobject]@{ Success = $false; RebootRequired = $false }
  }

  if ($result.StillMissing.Count -gt 0) {
    Add-OperationResult -Results $Diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail ("Still missing: {0}" -f ($result.StillMissing -join ', '))
    return [pscustomobject]@{ Success = $false; RebootRequired = $false }
  }

  Add-OperationResult -Results $Diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Completed' -Detail "All $($Features.Count) features installed. rebootRequiredByFeature: $($result.RebootRequired)"
  [pscustomobject]@{ Success = $true; RebootRequired = [bool]$result.RebootRequired }
}

function Invoke-PrereqInstaller {
  <#
    Downloads the small prerequisite installers (VC++ runtimes, URL Rewrite)
    on the orchestrator, pushes them via Copy-Item -ToSession, and installs
    them silently on the target. This is fine over PSRP because they are a
    few MB; the multi-GB Exchange installer is never pushed this way.
  #>
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [Parameter(Mandatory = $true)]
    [hashtable]$Installers,

    [Parameter(Mandatory = $true)]
    [System.Collections.ArrayList]$Diagnostics
  )

  $directorySetupScript = {
    param($directory)
    $null = New-Item -Path $directory -ItemType Directory -Force
  }

  $remoteDirectory = "C:\Windows\Temp\winkit-exchange-prereqs-$(New-Guid)"
  try {
    $null = Invoke-Command -Session $Session -ArgumentList $remoteDirectory -ScriptBlock $directorySetupScript -ErrorAction Stop
  }
  catch {
    Add-OperationResult -Results $Diagnostics -Target 'PrereqInstallers' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail (Get-RedactedError $_)
    return [pscustomobject]@{ Success = $false }
  }

  $localWork = Join-Path $env:TEMP "winkit-exchange-prereqs-$(New-Guid)"
  $null = New-Item -Path $localWork -ItemType Directory -Force
  $overallSuccess = $true
  $restartNeeded = $false

  try {
    foreach ($name in $Installers.Keys) {
      $url = $Installers[$name]
      $extension = if ($url -like '*.msi') { '.msi' } else { '.exe' }
      $fileName = "$name$extension"
      $localFile = Join-Path $localWork $fileName

      try {
        Invoke-WebRequest -Uri $url -OutFile $localFile -UseBasicParsing -ErrorAction Stop
        $signature = Get-AuthenticodeSignature -LiteralPath $localFile -ErrorAction Stop
        if ($signature.Status -ne 'Valid' -or
          $signature.SignerCertificate.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) -ne 'Microsoft Corporation') {
          throw 'The downloaded file requires a valid Microsoft Corporation signature.'
        }
      }
      catch {
        Add-OperationResult -Results $Diagnostics -Target $name -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail "Download or signature verification failed: $(Get-RedactedError $_)"
        $overallSuccess = $false
        break
      }

      try {
        Copy-Item -LiteralPath $localFile -Destination (Join-Path $remoteDirectory $fileName) -ToSession $Session -ErrorAction Stop
      }
      catch {
        Add-OperationResult -Results $Diagnostics -Target $name -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail "Copy to target failed: $(Get-RedactedError $_)"
        $overallSuccess = $false
        break
      }

      $installerScript = {
        param($directory, $file)
        $installer = Join-Path $directory $file
        $executable = $installer
        $argumentList = @('/install', '/quiet', '/norestart')
        if ($file -like '*.msi') {
          $executable = Join-Path $env:SystemRoot 'System32\msiexec.exe'
          $argumentList = @('/i', ('"{0}"' -f $installer), '/quiet', '/norestart')
        }
        $process = Start-Process -FilePath $executable -ArgumentList $argumentList -Wait -PassThru -NoNewWindow -ErrorAction Stop
        [pscustomobject]@{ ExitCode = $process.ExitCode }
      }

      $installResult = $null
      try {
        $installResult = Invoke-Command -Session $Session -ArgumentList $remoteDirectory, $fileName -ScriptBlock $installerScript -ErrorAction Stop
      }
      catch {
        Add-OperationResult -Results $Diagnostics -Target $name -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail (Get-RedactedError $_)
        $overallSuccess = $false
        break
      }

      if ($installResult.ExitCode -eq 3010) {
        $restartNeeded = $true
      }
      if ($installResult.ExitCode -notin @(0, 3010)) {
        Add-OperationResult -Results $Diagnostics -Target $name -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail "Installer exited with code $($installResult.ExitCode)."
        $overallSuccess = $false
        break
      }

      Add-OperationResult -Results $Diagnostics -Target $name -Source 'ExchangePrereq' -Action 'Install' -Status 'Completed' -Detail "Installed (exit code $($installResult.ExitCode))."
    }
  }
  finally {
    Remove-Item -LiteralPath $localWork -Recurse -Force -ErrorAction SilentlyContinue
  }

  [pscustomobject]@{
    Success        = $overallSuccess
    RebootRequired = $restartNeeded
  }
}

function Invoke-UcmaInstall {
  <#
    Installs UCMA 4.0 from the media staging directory (UCMARedist folder in
    the Exchange ISO).
  #>
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [Parameter(Mandatory = $true)]
    [string]$InstallerPath,

    [Parameter(Mandatory = $true)]
    [System.Collections.ArrayList]$Diagnostics
  )

  try {
    $ucmaScript = {
      param($installer)
      $process = Start-Process -FilePath $installer -ArgumentList @('/q') -Wait -PassThru -NoNewWindow -ErrorAction Stop
      [pscustomobject]@{ ExitCode = $process.ExitCode }
    }
    $result = Invoke-Command -Session $Session -ArgumentList $InstallerPath -ScriptBlock $ucmaScript -ErrorAction Stop
  }
  catch {
    Add-OperationResult -Results $Diagnostics -Target 'UCMA 4.0' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail (Get-RedactedError $_)
    return $false
  }

  if ($result.ExitCode -notin @(0, 3010)) {
    Add-OperationResult -Results $Diagnostics -Target 'UCMA 4.0' -Source 'ExchangePrereq' -Action 'Install' -Status 'Failed' -Detail "UCMA installer exited with code $($result.ExitCode)."
    return $false
  }

  Add-OperationResult -Results $Diagnostics -Target 'UCMA 4.0' -Source 'ExchangePrereq' -Action 'Install' -Status 'Completed' -Detail "Installed (exit code $($result.ExitCode))."
  $true
}

function Invoke-RebootTarget {
  <#
    Restarts the target and blocks until WinRM is confirmed back (authenticated
    probe with the reboot credential), rendering live progress. "WinRM is
    back" is only the connectivity floor; callers re-verify the relevant state
    afterwards.
  #>
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    [Parameter(Mandatory = $true)]
    [pscredential]$RebootCredential
  )

  $startedAt = (Get-Date).ToUniversalTime().ToString('o')
  $diagnostics = New-Object System.Collections.ArrayList

  if (-not $PSCmdlet.ShouldProcess($Server, 'Reboot and wait for WinRM to return')) {
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'WinRM' -Action 'Reboot' -Status 'Skipped' -Detail 'WhatIf - reboot skipped.'
    return Write-PhaseEnvelope -PhaseName 'reboot' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics
  }

  try {
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'WinRM' -Action 'Reboot' -Status 'Completed' -Detail 'Restarting target and waiting for WinRM (up to 15 minutes).'
    # WinRM can still answer on the old boot immediately after a restart request.
    $readBoot = {
      (Get-CimInstance Win32_OperatingSystem -ErrorAction Stop).LastBootUpTime.ToUniversalTime().Ticks
    }
    $before = Invoke-Command -ComputerName $Server -Credential $RebootCredential -ScriptBlock $readBoot -ErrorAction Stop
    if (-not $before) {
      throw 'Could not read the target boot time before restart.'
    }
    Restart-Computer -ComputerName $Server -Credential $RebootCredential -Force -ErrorAction Stop

    $rebootStartedAt = Get-Date
    $rebootDeadline = $rebootStartedAt.AddSeconds(900)
    $winrmBack = $false
    while (-not $winrmBack -and (Get-Date) -lt $rebootDeadline) {
      try {
        $after = Invoke-Command -ComputerName $Server -Credential $RebootCredential -ScriptBlock $readBoot -ErrorAction Stop
        $winrmBack = $after -and $after -ne $before
      }
      catch {
        $winrmBack = $false
      }
      $elapsedTime = (Get-Date) - $rebootStartedAt
      $elapsedSeconds = [int]$elapsedTime.TotalSeconds
      $rebootPct = [int][math]::Min(($elapsedSeconds / 900) * 100, 100)
      Write-Progress -Activity 'Rebooting target' -Status "waiting for WinRM ($elapsedSeconds s / 900 s)" -PercentComplete $rebootPct
      if (-not $winrmBack) {
        Start-Sleep -Seconds 5
      }
    }
    Write-Progress -Activity 'Rebooting target' -Completed

    if (-not $winrmBack) {
      throw 'WinRM did not come back within 900 seconds after the reboot.'
    }
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'WinRM' -Action 'Reboot' -Status 'Completed' -Detail 'WinRM confirmed back after reboot.'
    Write-PhaseEnvelope -PhaseName 'reboot' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics
  }
  catch {
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'WinRM' -Action 'Reboot' -Status 'Failed' -Detail (Get-RedactedError $_)
    Write-PhaseEnvelope -PhaseName 'reboot' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText (Get-RedactedError $_)
  }
}

# ---------------------------------------------------------------------------
# Phase: Validate
# ---------------------------------------------------------------------------

function Get-TargetForestFunctionalLevel {
  [CmdletBinding()]
  param(
    [Parameter(Mandatory = $true)]
    $Session,

    [Parameter(Mandatory = $true)]
    [string]
    $MemberDomain
  )

  $queryRootDse = {
    param($domain)
    # AD exposes this RootDSE attribute before bind. Read it on the target
    # without requiring RSAT or delegating the operator's WinRM credentials.
    Add-Type -AssemblyName System.DirectoryServices.Protocols -ErrorAction Stop
    $ldap = [System.DirectoryServices.Protocols.LdapConnection]::new($domain)
    try {
      $ldap.AuthType = [System.DirectoryServices.Protocols.AuthType]::Anonymous
      $ldap.AutoBind = $false
      $ldap.SessionOptions.ProtocolVersion = 3
      $ldap.Timeout = [timespan]::FromSeconds(15)
      $request = [System.DirectoryServices.Protocols.SearchRequest]::new(
        '', '(objectClass=*)', [System.DirectoryServices.Protocols.SearchScope]::Base, @('forestFunctionality')
      )
      $response = $ldap.SendRequest($request)
      $attribute = $response.Entries[0].Attributes['forestFunctionality']
      if ($null -ne $attribute -and $attribute.Count -eq 1) {
        $attribute.GetValues([string])[0]
      }
    }
    finally {
      $ldap.Dispose()
    }
  }

  $rawLevel = Invoke-Command -Session $Session -ScriptBlock $queryRootDse -ArgumentList $MemberDomain -ErrorAction Stop
  $level = 0
  if (-not [int]::TryParse($rawLevel, [ref]$level) -or $level -lt 0) {
    throw 'The domain controller did not return a valid forestFunctionality value.'
  }
  return $level
}

function Invoke-ValidatePhase {
  [CmdletBinding(SupportsShouldProcess = $true)]
  param()

  $startedAt = (Get-Date).ToUniversalTime().ToString('o')
  $diagnostics = New-Object System.Collections.ArrayList

  $session = New-TargetSession -SessionCredential $Credential -Diagnostics $diagnostics
  if (-not $session) {
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Could not establish a WinRM session to the target.'
  }

  $blocker = Get-TargetRebootBlocker -Session $session -Diagnostics $diagnostics
  if ($blocker) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $blocker.RebootRequired -ErrorText $blocker.Detail
  }

  # Remote-management channel pre-flight (non-blocking diagnostic).
  try {
    $reachability = Test-RemoteHostReachability -ComputerName $Server -ErrorAction Stop
    $channelDetail = (($reachability.Channels | ForEach-Object { "$($_.Source)=$($_.Status)" }) -join ', ')
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Reachability' -Action 'Preflight' -Status 'Completed' -Detail $channelDetail
  }
  catch {
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Reachability' -Action 'Preflight' -Status 'Warn' -Detail "Reachability probe failed: $(Get-RedactedError $_)"
  }

  $systemScript = {
    $computerSystem = Get-CimInstance -ClassName Win32_ComputerSystem
    $dotNetRelease = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -Name Release -ErrorAction SilentlyContinue).Release
    $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DeviceID="C:"' -ErrorAction SilentlyContinue
    $groupOutput = (whoami /groups) -join "`n"
    [pscustomobject]@{
      DomainRole       = $computerSystem.DomainRole
      Domain           = $computerSystem.Domain
      DotNetRelease    = $dotNetRelease
      FreeGigabytes    = if ($disk) { [math]::Round($disk.FreeSpace / 1GB, 1) } else { $null }
      SchemaAdmins     = ($groupOutput -match 'Schema Admins')
      EnterpriseAdmins = ($groupOutput -match 'Enterprise Admins')
      DomainAdmins     = ($groupOutput -match 'Domain Admins')
    }
  }

  $system = $null
  try {
    $system = Invoke-Command -Session $session -ScriptBlock $systemScript -ErrorAction Stop
  }
  catch {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Exchange' -Action 'Validate' -Status 'Failed' -Detail (Get-RedactedError $_)
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText (Get-RedactedError $_)
  }

  if ($system.DomainRole -ge 4) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Exchange' -Action 'Validate' -Status 'Failed' -Detail 'Target is a domain controller.'
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Exchange cannot be installed on a domain controller.'
  }

  if ($system.DomainRole -notin @(1, 3)) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Exchange' -Action 'Validate' -Status 'Failed' -Detail "DomainRole: $($system.DomainRole) - target is not domain-joined."
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'The target is not domain-joined. Exchange setup requires a functioning domain (run the AD controller script first).'
  }

  Add-OperationResult -Results $diagnostics -Target $Server -Source 'Exchange' -Action 'Validate' -Status 'Completed' -Detail "Target is domain-joined ($($system.Domain))."

  $forestLevelNames = @{
    6  = 'Windows Server 2012 R2'
    7  = 'Windows Server 2016'
    10 = 'Windows Server 2025'
  }
  try {
    $level = Get-TargetForestFunctionalLevel -Session $session -MemberDomain $system.Domain
    $observed = "level $level"
    if ($forestLevelNames.ContainsKey($level)) {
      $observed = "$($forestLevelNames[$level]) ($observed)"
    }
    $detail = "The forest containing '$($system.Domain)' uses $observed."
    $supported = $level -in $exchangeProfile.SupportedForestLevels
    if (-not $supported) {
      $allowed = $forestLevelNames[$exchangeProfile.SupportedForestLevels] -join ', '
      $detail += " Supported forest functional levels for ${ExchangeVersion}: $allowed."
    }
  }
  catch {
    $supported = $false
    $detail = "Could not determine the forest functional level for '$($system.Domain)': $(Get-RedactedError $_)"
  }

  $status = if ($supported) { 'Completed' } else { 'Failed' }
  Add-OperationResult -Results $diagnostics -Target 'ForestFunctionalLevel' -Source 'Exchange' -Action 'Validate' -Status $status -Detail $detail
  if (-not $supported) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText $detail
  }

  if (-not $system.DotNetRelease -or $system.DotNetRelease -lt $exchangeProfile.MinimumDotNetRelease) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    Add-OperationResult -Results $diagnostics -Target '.NET Framework' -Source 'Exchange' -Action 'Validate' -Status 'Failed' -Detail "Release $($system.DotNetRelease) is below the minimum $($exchangeProfile.MinimumDotNetRelease) (4.8)."
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'The .NET Framework version on the target does not meet the Exchange CU minimum.'
  }
  Add-OperationResult -Results $diagnostics -Target '.NET Framework' -Source 'Exchange' -Action 'Validate' -Status 'Completed' -Detail "Release $($system.DotNetRelease) meets the minimum."

  if ($system.FreeGigabytes -lt 30) {
    Add-OperationResult -Results $diagnostics -Target 'C:' -Source 'Exchange' -Action 'Validate' -Status 'Warn' -Detail "Free space: $($system.FreeGigabytes) GB - Exchange requires 30 GB free on the installation drive."
  }
  else {
    Add-OperationResult -Results $diagnostics -Target 'C:' -Source 'Exchange' -Action 'Validate' -Status 'Completed' -Detail "Free space: $($system.FreeGigabytes) GB."
  }

  if ($Mode -eq 'Full') {
    if (-not $system.SchemaAdmins -or -not $system.EnterpriseAdmins) {
      Add-OperationResult -Results $diagnostics -Target 'GroupMembership' -Source 'Exchange' -Action 'Validate' -Status 'Warn' -Detail 'The session does not show Schema Admins/Enterprise Admins membership. /PrepareSchema and /PrepareAD will fail without it; note that memberships granted after this session opened will not appear (stale Kerberos ticket).'
    }
    else {
      Add-OperationResult -Results $diagnostics -Target 'GroupMembership' -Source 'Exchange' -Action 'Validate' -Status 'Completed' -Detail 'Schema Admins and Enterprise Admins membership present in the current session.'
    }
  }

  if (-not (Test-MediaReachable -Session $session -Diagnostics $diagnostics)) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'validate' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText "Exchange media not reachable from the target at $ExchangeMediaPath. Stage Setup.exe on an SMB share or pre-mounted ISO reachable from the target; it is never transferred over WinRM."
  }

  if ($exchangeProfile.RequiresUcma) {
    $ucmaPath = Join-Path (Split-Path $ExchangeMediaPath -Parent) 'UCMARedist\UcmaRuntimeSetup.exe'
    $pathExistsScript = {
      param($path)
      Test-Path -LiteralPath $path -PathType Leaf
    }
    $ucmaPresent = Invoke-Command -Session $session -ArgumentList $ucmaPath -ScriptBlock $pathExistsScript -ErrorAction SilentlyContinue
    Add-OperationResult -Results $diagnostics -Target 'UCMA 4.0' -Source 'ExchangePrereq' -Action 'Validate' -Status $(if ($ucmaPresent) { 'Completed' } else { 'Warn' }) -Detail $(if ($ucmaPresent) { 'UCMA staging present in media.' } else { "UCMA staging not found at $ucmaPath." })
  }

  $featureInventoryScript = {
    param($featureNames)
    $missing = @(Get-WindowsFeature -Name $featureNames | Where-Object { -not $_.Installed } | ForEach-Object { $_.Name })
    [pscustomobject]@{
      Missing = $missing
    }
  }
  $featureState = $null
  try {
    $features = @(Get-TargetExchangeFeature -Session $session -Profile $exchangeProfile)
    $featureState = Invoke-Command -Session $session -ArgumentList (, $features) -ScriptBlock $featureInventoryScript -ErrorAction Stop
  }
  catch {
    Write-Verbose (Get-RedactedError $_)
  }
  if (-not $featureState) {
    Add-OperationResult -Results $diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Validate' -Status 'Warn' -Detail 'Could not inventory Windows features on the target.'
  }
  elseif ($featureState.Missing.Count -gt 0) {
    Add-OperationResult -Results $diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Validate' -Status 'Warn' -Detail ("$($featureState.Missing.Count) feature(s) not yet installed: {0}" -f ($featureState.Missing -join ', '))
  }
  else {
    Add-OperationResult -Results $diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Validate' -Status 'Completed' -Detail 'All Windows features checked by this profile are present.'
  }

  Remove-PSSession -Session $session -ErrorAction SilentlyContinue
  Write-PhaseEnvelope -PhaseName 'validate' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics
}

# ---------------------------------------------------------------------------
# Phase: Prepare
# ---------------------------------------------------------------------------

function Get-ExchangeDirectoryQuery {
  return {
    $computer = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
    if (-not $computer.PartOfDomain) {
      throw 'The preparation computer must be a domain member.'
    }

    # Query the configuration partition with Setup's identity before changing the forest.
    $auth = [DirectoryServices.AuthenticationTypes]'Secure, Signing, Sealing'
    $root = [DirectoryServices.DirectoryEntry]::new("LDAP://$($computer.Domain)/RootDSE")
    try {
      $root.psbase.AuthenticationType = $auth
      $root.psbase.RefreshCache([string[]]@('configurationNamingContext', 'dnsHostName'))
      $config = $root.psbase.Properties['configurationNamingContext'].Value
      $controller = $root.psbase.Properties['dnsHostName'].Value
    }
    finally {
      $root.psbase.Dispose()
    }
    if (-not $config -or -not $controller) {
      throw 'The domain controller did not return its configuration naming context.'
    }

    $configuration = [DirectoryServices.DirectoryEntry]::new("LDAP://$controller/$config")
    $configuration.psbase.AuthenticationType = $auth
    $search = [DirectoryServices.DirectorySearcher]::new($configuration)
    try {
      # Both bits identify an in-forest domain partition. Application partitions also have DNS names.
      $search.Filter = '(&(objectClass=crossRef)(systemFlags:1.2.840.113556.1.4.803:=3)(!(enabled=FALSE)))'
      $null = $search.PropertiesToLoad.Add('dnsRoot')
      $search.PageSize = 100
      $partitions = $search.FindAll()
      try {
        $domains = @(foreach ($partition in $partitions) {
            $partition.Properties['dnsroot']
          })
      }
      finally {
        $partitions.Dispose()
      }

      $search.Filter = '(objectClass=msExchOrganizationContainer)'
      $search.PropertiesToLoad.Clear()
      $null = $search.PropertiesToLoad.Add('name')
      $org = $search.FindOne()
      [pscustomobject]@{
        Controller   = $controller
        Domains      = $domains
        Organization = if ($org) { [string]$org.Properties['name'][0] }
      }
    }
    finally {
      $search.Dispose()
      $configuration.psbase.Dispose()
    }
  }
}

function Invoke-PreparePhase {
  [CmdletBinding(SupportsShouldProcess = $true)]
  param()

  $startedAt = (Get-Date).ToUniversalTime().ToString('o')
  $diagnostics = New-Object System.Collections.ArrayList

  if ($Mode -eq 'ManagementTools') {
    Add-OperationResult -Results $diagnostics -Target 'Preparation' -Source 'ExchangeSetup' -Action 'Prepare' -Status 'Skipped' -Detail 'ManagementTools mode does not run schema/AD/domain preparation stages.'
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics
  }

  if (-not $ConfirmSchemaExtension) {
    Add-OperationResult -Results $diagnostics -Target '/PrepareSchema' -Source 'ExchangeSetup' -Action 'Prepare' -Status 'Failed' -Detail 'Confirmation switch missing.'
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText '/PrepareSchema extends the schema for the entire forest and is effectively irreversible. Pass -ConfirmSchemaExtension to proceed, after verifying the target forest and Exchange version.'
  }

  if ($LocalPrepare) {
    $session = New-TargetSession -Loopback -Diagnostics $diagnostics
  }
  else {
    $session = New-TargetSession -SessionCredential $Credential -ConfigurationName $PreparationConfigurationName -Diagnostics $diagnostics
  }
  if (-not $session) {
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Could not establish a WinRM session to the target.'
  }

  $blocker = Get-TargetRebootBlocker -Session $session -Diagnostics $diagnostics
  if ($blocker) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $blocker.RebootRequired -ErrorText $blocker.Detail
  }

  try {
    $directory = Invoke-Command -Session $session -ScriptBlock (Get-ExchangeDirectoryQuery) -ErrorAction Stop
    if (-not $directory.Controller) {
      throw 'The preparation session returned no directory result.'
    }
    if (-not $directory.Domains) {
      throw 'The domain controller returned no readable domain partitions.'
    }
    Add-OperationResult -Results $diagnostics -Target 'DirectoryAuthentication' -Source 'ExchangeSetup' -Action 'Prepare' -Status 'Completed' -Detail "Read the Exchange configuration on $($directory.Controller) using the preparation session identity."
  }
  catch {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    $detail = "The preparation session could not read the target forest. $(Get-RedactedError $_) Run -LocalPrepare from an elevated domain sign-in on the preparation computer, or select an AD-capable WinRM endpoint with -PreparationConfigurationName."
    Add-OperationResult -Results $diagnostics -Target 'DirectoryAuthentication' -Source 'ExchangeSetup' -Action 'Prepare' -Status 'Failed' -Detail $detail
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText $detail
  }

  if ($DomainName -notin $directory.Domains) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    $detail = "The requested domain '$DomainName' is absent from the domain partitions on '$($directory.Controller)'."
    Add-OperationResult -Results $diagnostics -Target 'DomainName' -Source 'ExchangeSetup' -Action 'Prepare' -Status 'Failed' -Detail $detail
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText $detail
  }

  # Remoting can deserialize a missing search result as a truthy object with an empty string value.
  $existingOrganization = [string]$directory.Organization
  if ($existingOrganization -and $existingOrganization -ne $OrganizationName) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    $detail = "The forest contains Exchange organization '$existingOrganization'. The requested organization is '$OrganizationName'."
    Add-OperationResult -Results $diagnostics -Target 'OrganizationName' -Source 'ExchangeSetup' -Action 'Prepare' -Status 'Failed' -Detail $detail
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText $detail
  }

  if (-not (Test-MediaReachable -Session $session -Diagnostics $diagnostics)) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText "Exchange media not reachable from the target at $ExchangeMediaPath."
  }

  if ($exchangeProfile.PrepareFeatures -and -not $WhatIfPreference) {
    if (-not $PSCmdlet.ShouldProcess($Server, 'Ensure RSAT-ADDS is installed before preparing Active Directory')) {
      Remove-PSSession -Session $session -ErrorAction SilentlyContinue
      return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'The Active Directory preparation prerequisites were declined.'
    }

    $features = Install-ExchangeFeature -Session $session -Features $exchangeProfile.PrepareFeatures -Diagnostics $diagnostics
    if (-not $features.Success -or $features.RebootRequired) {
      Remove-PSSession -Session $session -ErrorAction SilentlyContinue
      return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $features.RebootRequired -ErrorText 'RSAT-ADDS must be fully installed before forest preparation. Review the feature result, then resume at Prepare.'
    }
  }

  $licenseFlag = $exchangeProfile.LicenseFlag

  $schemaStep = Invoke-SetupExeStep -Session $session -SetupExe $ExchangeMediaPath -Arguments @('/PrepareSchema', $licenseFlag) -StepName '/PrepareSchema' -Diagnostics $diagnostics
  if (-not $schemaStep.Success) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText '/PrepareSchema failed. Review the log excerpt in diagnostics (or run CSS-Exchange SetupLogReviewer on the target for a deeper post-mortem). Setup.exe is resumable: fix the cause and re-run.'
  }

  $adArguments = @('/PrepareAD', $licenseFlag)
  if (-not $existingOrganization) {
    $adArguments += "/OrganizationName:`"$OrganizationName`""
  }
  $adStep = Invoke-SetupExeStep -Session $session -SetupExe $ExchangeMediaPath -Arguments $adArguments -StepName '/PrepareAD' -Diagnostics $diagnostics
  if (-not $adStep.Success) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText '/PrepareAD failed. Review the log excerpt in diagnostics (or run CSS-Exchange SetupLogReviewer on the target for a deeper post-mortem). Setup.exe is resumable: fix the cause and re-run.'
  }

  $domainStep = Invoke-SetupExeStep -Session $session -SetupExe $ExchangeMediaPath -Arguments @("/PrepareDomain:$DomainName", $licenseFlag) -StepName '/PrepareDomain' -Diagnostics $diagnostics
  Remove-PSSession -Session $session -ErrorAction SilentlyContinue

  if (-not $domainStep.Success) {
    return Write-PhaseEnvelope -PhaseName 'prepare' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText '/PrepareDomain failed. Review the log excerpt in diagnostics (or run CSS-Exchange SetupLogReviewer on the target for a deeper post-mortem). Setup.exe is resumable: fix the cause and re-run.'
  }

  Write-PhaseEnvelope -PhaseName 'prepare' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics
}

# ---------------------------------------------------------------------------
# Phase: Install
# ---------------------------------------------------------------------------

function Assert-LocalMailboxTarget {
  param(
    [Parameter(Mandatory = $true)]
    $Session
  )

  $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
  $principal = [Security.Principal.WindowsPrincipal]::new($identity)
  if ($PSSenderInfo -or -not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw 'Run -LocalInstall from an elevated domain sign-in directly on the Mailbox server.'
  }

  $computer = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
  if ($computer.DomainRole -ne 3 -or $computer.Domain -ne $DomainName -or $env:USERDOMAIN -eq $env:COMPUTERNAME) {
    throw "Sign in with a domain account on a member server in '$DomainName'."
  }

  $level = Get-TargetForestFunctionalLevel -Session $Session -MemberDomain $computer.Domain
  if ($level -notin $exchangeProfile.SupportedForestLevels) {
    throw "Unsupported forest functional level $level for $ExchangeVersion."
  }

  $query = Get-ExchangeDirectoryQuery
  $directory = & $query
  if ($DomainName -notin $directory.Domains -or [string]::IsNullOrWhiteSpace($directory.Organization) -or
    $directory.Organization -ne $OrganizationName) {
    throw "Could not confirm the prepared organization '$OrganizationName' in '$DomainName'. Check Prepare before installing."
  }
}

function Get-ExchangeServiceTimeoutScript {
  # The same code runs remotely during staging and locally around Mailbox Setup.
  # Keep the original value and the boot that staged it in one protected value.
  {
    param(
      [Parameter(Mandatory = $true)]
      [ValidateSet('Stage', 'Check', 'Restore')]
      [string]
      $Action,

      [string]
      $ExpectedState,

      [string]
      $Path = 'HKLM:\SYSTEM\CurrentControlSet\Control'
    )

    $ErrorActionPreference = 'Stop'
    $name = 'ServicesPipeTimeout'
    $marker = 'WinkitExchangeServiceTimeout'
    $minimum = 60000
    $key = Get-Item -LiteralPath $path
    $state = $key.GetValue($marker)
    if ($null -eq $state -and $Action -eq 'Check') {
      return
    }

    $current = $key.GetValue($name)
    if ($null -ne $current -and $key.GetValueKind($name) -ne 'DWord') {
      throw 'ServicesPipeTimeout is not a DWORD. Review the existing setting.'
    }

    # A DWORD with the high bit set is read as a negative Int32.
    if ($null -eq $state -and $null -ne $current -and ($current -ge $minimum -or $current -lt 0) -and $Action -eq 'Stage') {
      return
    }

    if ($Action -ne 'Restore') {
      # A clock correction during domain join must not count as a reboot.
      $filter = @{
        LogName      = 'System'
        ProviderName = 'Microsoft-Windows-Kernel-General'
        Id           = 12
      }
      $boot = (Get-WinEvent -FilterHashtable $filter -MaxEvents 1).RecordId
      if (-not $boot) {
        throw 'Could not identify the last Windows startup event.'
      }
    }

    if ($null -eq $state -and $Action -eq 'Stage') {
      $original = 'absent'
      if ($null -ne $current) {
        $original = [string]$current
      }

      $state = "$original|$boot"
      $null = New-ItemProperty -LiteralPath $path -Name $marker -PropertyType String -Value $state
      try {
        $null = New-ItemProperty -LiteralPath $path -Name $name -PropertyType DWord -Value $minimum -Force
      }
      catch {
        if ($key.GetValue($name) -eq $current) {
          Remove-ItemProperty -LiteralPath $path -Name $marker
        }
        throw
      }
    }

    if ($state -isnot [string] -or $state -cnotmatch '^(absent|[0-9]{1,5})\|([1-9][0-9]{0,17})$') {
      throw 'Invalid WinkitExchangeServiceTimeout backup. Check the original service timeout before continuing.'
    }

    $original = $Matches[1]
    $stagedBoot = [long]$Matches[2]
    if ($original -ne 'absent' -and [int]$original -ge $minimum) {
      throw 'Unexpected original service timeout in the backup.'
    }
    if ($key.GetValue($name) -ne $minimum -or $key.GetValue($marker) -ne $state) {
      throw 'The staged service timeout or backup changed. Review both values before continuing.'
    }

    if ($Action -eq 'Restore') {
      if ($ExpectedState -cne $state) {
        throw 'The service timeout backup changed during Setup. Review it before restoring.'
      }

      if ($original -eq 'absent') {
        Remove-ItemProperty -LiteralPath $path -Name $name
      }
      else {
        $null = New-ItemProperty -LiteralPath $path -Name $name -PropertyType DWord -Value ([int]$original) -Force
      }
      $restored = $key.GetValue($name)
      if (($original -eq 'absent' -and $null -ne $restored) -or
        ($original -ne 'absent' -and $restored -ne [int]$original)) {
        throw 'Could not verify the restored ServicesPipeTimeout. The backup has been retained.'
      }
      Remove-ItemProperty -LiteralPath $path -Name $marker
      return
    }

    [pscustomobject]@{
      State          = $state
      RebootRequired = $boot -le $stagedBoot
    }
  }
}

function Invoke-InstallPhase {
  [CmdletBinding(SupportsShouldProcess = $true)]
  param()

  $startedAt = (Get-Date).ToUniversalTime().ToString('o')
  $diagnostics = New-Object System.Collections.ArrayList
  $licenseFlag = $exchangeProfile.LicenseFlag
  $rebootRequired = $false

  $action = "Install Exchange $ExchangeVersion ($Mode) prerequisites and role"
  if ($PrerequisitesOnly) {
    $action = "Stage Exchange $ExchangeVersion prerequisites only"
    if ($ExtendServiceTimeout) {
      $action += ' and temporarily raise the system-wide service timeout to at least 60 seconds'
    }
  }
  elseif ($LocalInstall) {
    $action = "Run local Exchange $ExchangeVersion Mailbox Setup"
  }

  if (-not $PSCmdlet.ShouldProcess($Server, $action)) {
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Exchange' -Action 'Install' -Status 'Skipped' -Detail 'WhatIf - install phase skipped.'
    return Write-PhaseEnvelope -PhaseName 'install' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics
  }

  if ($LocalInstall) {
    $session = New-TargetSession -Loopback -Diagnostics $diagnostics
  }
  else {
    $session = New-TargetSession -SessionCredential $Credential -Diagnostics $diagnostics
  }
  if (-not $session) {
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Could not establish a WinRM session to the target.'
  }

  $blocker = Get-TargetRebootBlocker -Session $session -Diagnostics $diagnostics
  if ($blocker) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $blocker.RebootRequired -ErrorText $blocker.Detail
  }

  if (-not (Test-MediaReachable -Session $session -Diagnostics $diagnostics)) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText "Exchange media not reachable from the target at $ExchangeMediaPath."
  }

  if ($LocalInstall) {
    try {
      Assert-LocalMailboxTarget -Session $session
      $launch = @{
        RunLocally  = $true
        Session     = $session
        SetupExe    = $ExchangeMediaPath
        Arguments   = @('/Mode:Install', '/Roles:Mailbox', $licenseFlag, '/InstallWindowsComponents')
        StepName    = '/Mode:Install /Roles:Mailbox'
        Diagnostics = $diagnostics
      }
      $timeoutScript = Get-ExchangeServiceTimeoutScript
      $timeout = & $timeoutScript -Action Check
      if ($timeout -and $timeout.RebootRequired) {
        $rebootRequired = $true
        throw 'Restart the Mailbox server to activate the staged service timeout before running -LocalInstall.'
      }

      try {
        $step = Invoke-SetupExeStep @launch
      }
      finally {
        if ($timeout) {
          $rebootRequired = $true
          & $timeoutScript -Action Restore -ExpectedState $timeout.State
          $detail = 'Restored the original service timeout. Restart the server after Setup exits to apply it.'
          Add-OperationResult -Results $diagnostics -Target 'ServicesPipeTimeout' -Source 'ExchangeSetup' -Action 'Restore' -Status 'Completed' -Detail $detail
        }
      }
      if (-not $step.Success) {
        throw 'Local Mailbox Setup did not confirm success. Review ExchangeSetup.log and the job status before retrying.'
      }
      return Write-PhaseEnvelope -PhaseName 'install' -Success $true -StartedAt $startedAt `
        -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $rebootRequired
    }
    catch {
      $detail = Get-RedactedError $_
      Add-OperationResult -Results $diagnostics -Target $Server -Source 'ExchangeSetup' -Action 'Install' -Status 'Failed' -Detail $detail
      return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt `
        -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $rebootRequired -ErrorText $detail
    }
    finally {
      Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    }
  }

  try {
    $features = @(Get-TargetExchangeFeature -Session $session -Profile $exchangeProfile)
  }
  catch {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt `
      -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText (Get-RedactedError $_)
  }
  $featureResult = Install-ExchangeFeature -Session $session -Features $features -Diagnostics $diagnostics
  if (-not $featureResult.Success) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Windows feature install failed.'
  }

  # Controlled reboot when the feature install demands it; never let an
  # installer's own auto-reboot fire mid-remote-session.
  if ($featureResult.RebootRequired) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    $rebootEnvelope = Invoke-RebootTarget -RebootCredential $Credential
    $rebootEnvelope | Write-Output
    if (-not $rebootEnvelope.success) {
      $rebootRequired = $true
      return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'The controlled reboot after the feature install failed. Re-run with -Phase Install -Finish to resume.'
    }
    $rebootRequired = $true
    $session = New-TargetSession -SessionCredential $Credential -Diagnostics $diagnostics
    if (-not $session) {
      return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Could not re-establish the WinRM session after the reboot.'
    }
    $featureInventoryScript = {
      param($featureNames)
      $missing = @(Get-WindowsFeature -Name $featureNames | Where-Object { -not $_.Installed } | ForEach-Object { $_.Name })
      [pscustomobject]@{ Missing = $missing }
    }
    $featureCheck = Invoke-Command -Session $session -ArgumentList (, $features) -ScriptBlock $featureInventoryScript -ErrorAction Stop
    if ($featureCheck.Missing.Count -gt 0) {
      Remove-PSSession -Session $session -ErrorAction SilentlyContinue
      return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText "Features did not persist after reboot; still missing: $($featureCheck.Missing -join ', ')"
    }
    Add-OperationResult -Results $diagnostics -Target 'WindowsFeatures' -Source 'ExchangePrereq' -Action 'Install' -Status 'Completed' -Detail 'Features confirmed present after reboot.'
  }

  $prereqResult = Invoke-PrereqInstaller -Session $session -Installers $exchangeProfile.PrereqInstallers -Diagnostics $diagnostics
  if (-not $prereqResult.Success) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Prerequisite installer failed. Fix the cause and re-run with -Phase Install -Finish.'
  }

  if ($PrerequisitesOnly) {
    $rebootRequired = [bool]$prereqResult.RebootRequired
    try {
      if ($ExtendServiceTimeout) {
        $timeout = Invoke-Command -Session $session -ScriptBlock (Get-ExchangeServiceTimeoutScript) -ArgumentList 'Stage' -ErrorAction Stop
        $detail = 'The configured service timeout already allows at least 60 seconds. No change required.'
        if ($timeout) {
          $rebootRequired = $rebootRequired -or $timeout.RebootRequired
          $detail = 'Staged a 60-second service timeout. Local Install will restore the previous setting.'
        }
        Add-OperationResult -Results $diagnostics -Target 'ServicesPipeTimeout' -Source 'ExchangePrereq' -Action 'Stage' -Status 'Completed' -Detail $detail
      }
    }
    catch {
      $detail = Get-RedactedError $_
      Add-OperationResult -Results $diagnostics -Target 'ServicesPipeTimeout' -Source 'ExchangePrereq' -Action 'Stage' -Status 'Failed' -Detail $detail
      return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt `
        -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $rebootRequired -ErrorText $detail
    }
    finally {
      Remove-PSSession -Session $session -ErrorAction SilentlyContinue
    }

    $detail = 'Prerequisites staged. Run -LocalInstall on the Mailbox server after completing Prepare and any required restart.'
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'ExchangePrereq' -Action 'Stage' -Status 'Completed' -Detail $detail
    return Write-PhaseEnvelope -PhaseName 'install' -Success $true -StartedAt $startedAt `
      -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $rebootRequired
  }

  if ($exchangeProfile.RequiresUcma) {
    $ucmaPath = Join-Path (Split-Path $ExchangeMediaPath -Parent) 'UCMARedist\UcmaRuntimeSetup.exe'
    $ucmaOk = Invoke-UcmaInstall -Session $session -InstallerPath $ucmaPath -Diagnostics $diagnostics
    if (-not $ucmaOk) {
      Remove-PSSession -Session $session -ErrorAction SilentlyContinue
      return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'UCMA 4.0 install failed.'
    }
  }

  $role = $exchangeProfile.Roles[$Mode]
  $setupArgs = @('/Mode:Install', "/Roles:$role", $licenseFlag)
  if ($exchangeProfile.SetupWindowsComponents) {
    $setupArgs += '/InstallWindowsComponents'
  }
  elseif ($Mode -eq 'Full') {
    $setupArgs += "/OrganizationName:`"$OrganizationName`""
  }

  $installStep = Invoke-SetupExeStep -Session $session -SetupExe $ExchangeMediaPath -Arguments $setupArgs -StepName "/Mode:Install /Roles:$role" -Diagnostics $diagnostics
  Remove-PSSession -Session $session -ErrorAction SilentlyContinue

  if (-not $installStep.Success) {
    return Write-PhaseEnvelope -PhaseName 'install' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText "Exchange role install failed. Review the log excerpt in diagnostics (or run CSS-Exchange SetupLogReviewer on the target for a deeper post-mortem). Setup.exe is resumable: fix the cause and re-run with -Phase Install -Finish."
  }

  Write-PhaseEnvelope -PhaseName 'install' -Success $true -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -RebootRequired $rebootRequired
}

# ---------------------------------------------------------------------------
# Phase: Verify
# ---------------------------------------------------------------------------

function Invoke-VerifyPhase {
  [CmdletBinding(SupportsShouldProcess = $true)]
  param()

  $startedAt = (Get-Date).ToUniversalTime().ToString('o')
  $diagnostics = New-Object System.Collections.ArrayList

  $session = New-TargetSession -SessionCredential $Credential -Diagnostics $diagnostics
  if (-not $session) {
    return Write-PhaseEnvelope -PhaseName 'verify' -Success $false -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText 'Could not establish a WinRM session to the target.'
  }

  $exchangeSession = $null
  $exchangeModule = $null
  $target = 'ExchangeManagementShell'
  $success = $true
  $errorText = $null
  try {
    if ($Mode -eq 'ManagementTools') {
      $loadTools = {
        Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop
      }
      Invoke-Command -Session $session -ScriptBlock $loadTools -ErrorAction Stop
      Add-OperationResult -Results $diagnostics -Target $target -Source 'Exchange' -Action 'Verify' -Status 'Completed' -Detail 'Management Tools snap-in loaded.'
    }
    else {
      $target = 'ExchangeServices'
      $readServices = {
        $system = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $serviceNames = @(
          'MSExchangeADTopology', 'MSExchangeIS', 'MSExchangeTransport', 'MSExchangeFrontEndTransport',
          'MSExchangeMailboxAssistants', 'MSExchangeRepl', 'MSExchangeRPC', 'MSExchangeDagMgmt', 'W3SVC'
        )
        $services = foreach ($name in $serviceNames) {
          $service = Get-Service -Name $name -ErrorAction SilentlyContinue
          [pscustomobject]@{
            Name   = $name
            Status = if ($service) { $service.Status.ToString() } else { 'Missing' }
          }
        }
        [pscustomobject]@{
          Name     = $system.Name
          Fqdn     = "$($system.DNSHostName).$($system.Domain)"
          Services = @($services)
        }
      }
      $inventory = Invoke-Command -Session $session -ScriptBlock $readServices -ErrorAction Stop
      foreach ($service in $inventory.Services) {
        $status = 'Completed'
        if ($service.Status -ne 'Running') {
          $success = $false
          $status = 'Failed'
        }
        Add-OperationResult -Results $diagnostics -Target $service.Name -Source 'ExchangeService' -Action 'Verify' -Status $status -Detail $service.Status
      }

      # Use the member's DNS name for Kerberos even when the initial WinRM target was an IP.
      $target = 'ExchangeManagementShell'
      $connection = @{
        ConfigurationName = 'Microsoft.Exchange'
        ConnectionUri     = [uribuilder]::new('http', $inventory.Fqdn, 80, '/PowerShell/').Uri
        Authentication    = 'Kerberos'
        Credential        = $Credential
        ErrorAction       = 'Stop'
      }
      $exchangeSession = New-PSSession @connection
      $exchangeModule = Import-PSSession -Session $exchangeSession -CommandName Get-ExchangeServer, Get-MailboxDatabase -Prefix WinkitVerify -DisableNameChecking -ErrorAction Stop
      Add-OperationResult -Results $diagnostics -Target $target -Source 'Exchange' -Action 'Verify' -Status 'Completed' -Detail "Connected to the Exchange management endpoint on $($inventory.Fqdn)."

      $target = 'Get-ExchangeServer'
      $serverInfo = Get-WinkitVerifyExchangeServer -Identity $inventory.Name -ErrorAction Stop
      if (-not $serverInfo.Name -or $serverInfo.Name -ne $inventory.Name) {
        throw "Exchange did not return the expected server '$($inventory.Name)'."
      }
      Add-OperationResult -Results $diagnostics -Target $serverInfo.Name -Source 'ExchangeServer' -Action 'Verify' -Status 'Completed' -Detail "Version: $($serverInfo.AdminDisplayVersion), roles: $($serverInfo.ServerRole)"

      $target = 'Get-MailboxDatabase'
      $databases = @(Get-WinkitVerifyMailboxDatabase -Server $inventory.Name -Status -ErrorAction Stop)
      $mounted = @($databases | Where-Object { $_.Mounted -eq $true })
      $status = 'Completed'
      if ($databases.Count -eq 0 -or $mounted.Count -lt $databases.Count) {
        $status = 'Warn'
      }
      Add-OperationResult -Results $diagnostics -Target 'MailboxDatabases' -Source 'ExchangeServer' -Action 'Verify' -Status $status -Detail "$($mounted.Count) of $($databases.Count) databases mounted."
    }
  }
  catch {
    $success = $false
    $errorText = "${target}: $(Get-RedactedError $_)"
    Add-OperationResult -Results $diagnostics -Target $target -Source 'Exchange' -Action 'Verify' -Status 'Failed' -Detail $errorText
  }
  finally {
    if ($exchangeModule) {
      Remove-Module -ModuleInfo $exchangeModule -ErrorAction SilentlyContinue
    }
    if ($exchangeSession) {
      Remove-PSSession -Session $exchangeSession -ErrorAction SilentlyContinue
    }
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
  }
  if (-not $success -and -not $errorText) {
    $errorText = 'One or more required Exchange services failed verification.'
  }
  Write-PhaseEnvelope -PhaseName 'verify' -Success $success -StartedAt $startedAt -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText $errorText
}

# ---------------------------------------------------------------------------
# Main flow
# ---------------------------------------------------------------------------

$phaseOrder = @('Validate', 'Prepare', 'Install', 'Verify')

if ($LocalPrepare) {
  $Server = $env:COMPUTERNAME
  $Mode = 'Full'
  $Phase = 'Prepare'
}

if ($PSCmdlet.ParameterSetName -eq 'LocalInstall' -and -not $LocalInstall) {
  throw 'Specify -LocalInstall to run the local installation.'
}

if ($LocalInstall) {
  $Server = $env:COMPUTERNAME
  $Mode = 'Full'
  $Phase = 'Install'
}

if ($ExtendServiceTimeout -and -not $PrerequisitesOnly) {
  throw '-ExtendServiceTimeout requires -PrerequisitesOnly.'
}

if (($LocalInstall -or $PrerequisitesOnly) -and
  ($Phase -ne 'Install' -or $Finish -or $Mode -ne 'Full' -or $ExchangeVersion -ne 'SE-CU1')) {
  throw 'Select -ExchangeVersion SE-CU1 and either -LocalInstall or -Mode Full -Phase Install -PrerequisitesOnly without -Finish.'
}

if ($Phase) {
  $startIndex = [array]::IndexOf($phaseOrder, $Phase)
  if ($Finish) {
    $phasesToRun = $phaseOrder[$startIndex..($phaseOrder.Length - 1)]
  }
  else {
    $phasesToRun = @($Phase)
  }
}
else {
  if ($Finish) {
    Write-Error '-Finish is only meaningful together with -Phase (it resumes the run from that phase to the end).'
    exit 1
  }
  $phasesToRun = @($phaseOrder)
}

$exchangeProfile = Get-ExchangePrerequisiteProfile -Version $ExchangeVersion -Mode $Mode

Write-Log -Message "Target: $Server | Domain: $DomainName | Mode: $Mode | Version: $ExchangeVersion | Phases: $($phasesToRun -join ', ')" -Color Cyan

$overallSuccess = $true

foreach ($phaseName in $phasesToRun) {
  $envelope = $null
  try {
    switch ($phaseName) {
      'Validate' {
        $envelope = Invoke-ValidatePhase
      }
      'Prepare' {
        $envelope = Invoke-PreparePhase
      }
      'Install' {
        $envelope = Invoke-InstallPhase
      }
      'Verify' {
        $envelope = Invoke-VerifyPhase
      }
    }
  }
  catch {
    $diagnostics = New-Object System.Collections.ArrayList
    $errorText = Get-RedactedError $_
    Add-OperationResult -Results $diagnostics -Target $Server -Source 'Orchestrator' -Action 'Phase' -Status 'Failed' -Detail $errorText
    $envelope = Write-PhaseEnvelope -PhaseName $phaseName -Success $false -StartedAt (Get-Date).ToUniversalTime().ToString('o') -CompletedAt (Get-Date).ToUniversalTime().ToString('o') -Diagnostics $diagnostics -ErrorText $errorText
  }

  if ($envelope) {
    $envelope | Write-Output
  }

  if ($envelope -and -not $envelope.success) {
    $overallSuccess = $false
    break
  }
}

if ($overallSuccess) {
  Write-Log -Message 'All requested phases completed successfully.' -Color Green
  exit 0
}

Write-Log -Message 'One or more phases failed - see the envelopes above.' -Color Red
exit 1
