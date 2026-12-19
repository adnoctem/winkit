# Server

Prepare and inspect Active Directory, DHCP, Exchange, Group Policy, and WSUS servers.

| Task                                                                        | Guide                                                   |
| --------------------------------------------------------------------------- | ------------------------------------------------------- |
| Export AD users, computers, and groups, or generate the `plead` account map | [Active Directory exports](Active-Directory-Exports.md) |
| Find server scripts and their requirements                                  | [Script catalogue](../../../scripts/Server/README.md)   |

## Open the installed toolkit

The [winkit installer](../../../dist/README.md) supplies the pinned module dependency. Use x64 Windows PowerShell 5.1 or PowerShell 7 on x64
Windows. Select the directory matching your installation:

```powershell
# Default CurrentUser installation.
Set-Location -LiteralPath "$env:LOCALAPPDATA\Programs\winkit"
```

```powershell
# Default AllUsers installation.
Set-Location -LiteralPath "$env:ProgramFiles\winkit"
```

For a custom installation, use the location chosen with `WINKIT_INSTALL_PATH`. Run the guides from that directory.

The AD read scripts need the ActiveDirectory PowerShell module and connectivity to AD Web Services. They do not need elevation, but the
account must be able to read the selected objects. Store exports, maps, and reports **outside the managed winkit directory** in a folder
whose access is restricted to the administrators who handle the account data.

## Create a new forest for Exchange

For a standalone server with a static address and WinRM configured, supply its local administrator credential and a separate directory
recovery password. To create a Windows Server 2016 forest and domain on Server 2025, run all three phases with `-FunctionalLevel 2016`.

```powershell
$localAdmin = Get-Credential
$dsrm = Read-Host 'Directory Services Restore Mode password' -AsSecureString
.\scripts\Server\ADDS\Initialize-ADController.ps1 -Server '192.0.2.10' -Credential $localAdmin `
  -DomainName 'corp.example.com' -DomainNetbiosName 'CORP' -SafeModeAdministratorPassword $dsrm -FunctionalLevel 2016
```

Repeat the selection when resuming individual phases. Verify checks both levels. Omitting the option uses the AD DS defaults. This script
leaves existing levels unchanged.
[Microsoft lists the functional levels for new forests](https://learn.microsoft.com/en-us/powershell/module/addsdeployment/install-addsforest).

## Prepare Active Directory for Exchange

Sign in to the preparation computer with a domain account that has the required Exchange preparation rights. Use an elevated console in the
schema master's domain and AD site. From the installed winkit directory, run the following command with your domain, organization name and
mounted Setup path. The confirmation switch authorizes a forest-wide schema change.

```powershell
.\scripts\Server\Exchange\Initialize-ExchangeServer.ps1 -LocalPrepare -ExchangeVersion SE-CU1 `
  -DomainName 'corp.example.com' -OrganizationName 'Contoso' -ExchangeMediaPath 'D:\Setup.exe' -ConfirmSchemaExtension
```

For remote preparation, `-PreparationConfigurationName` selects an existing WinRM endpoint whose execution identity can authenticate to AD
and run Exchange Setup. Prepare checks directory access before installing prerequisites or launching Setup.
[Microsoft's preparation requirements](https://learn.microsoft.com/en-us/exchange/plan-and-deploy/prepare-ad-and-domains)

## Stage prerequisites and install Exchange SE CU1

Use this split workflow if Setup cannot authenticate to AD through the remote session. Join the Mailbox server to the domain and mount the
CU1 DVD as `D:`. From the installed toolkit on the management computer with Internet access, validate the server and stage the Microsoft
prerequisites. The prerequisite phase can restart the server to finish adding features.

```powershell
$remote = @{
  Server            = 'ex01.corp.example.com'
  Credential        = Get-Credential
  Mode              = 'Full'
  DomainName        = 'corp.example.com'
  OrganizationName  = 'Contoso'
  ExchangeMediaPath = 'D:\Setup.exe'
  ExchangeVersion   = 'SE-CU1'
}
.\scripts\Server\Exchange\Initialize-ExchangeServer.ps1 @remote -Phase Validate
```

After validation succeeds, run the staging command. It installs the
[Windows components for SE CU1](https://learn.microsoft.com/en-us/exchange/plan-and-deploy/prerequisites) for Server Core or Desktop
Experience before Setup runs its readiness checks. Allow time for Windows to finish servicing and restart. If Setup reports
`PendingRebootWindowsComponents`, restart the Mailbox server and repeat staging before retrying Setup.

If the server needs extra time to start services, append `-ExtendServiceTimeout` to the staging command. The switch raises the Windows
service startup timeout to 60 seconds for **all services on the Mailbox server**. It preserves longer settings.
[Windows applies a changed timeout at restart](https://learn.microsoft.com/en-us/troubleshoot/windows-server/system-management-components/service-not-start-events-7000-7011-time-out-error).

```powershell
.\scripts\Server\Exchange\Initialize-ExchangeServer.ps1 @remote -Phase Install -PrerequisitesOnly
```

After successful staging, restart the Mailbox server if requested. [Prepare Active Directory](#prepare-active-directory-for-exchange) if you
have not already done so. Local SE CU1 Prepare and Install keep the operator's Windows profile loaded during Setup, even when WinRM
restarts. Use an elevated domain sign-in with Exchange installation rights and local WinRM enabled. Keep the session open.

Run the following command on the Mailbox server. It checks the prepared organization and runs unattended Setup with diagnostic data sharing
off. It accepts the Exchange license and makes no prerequisite downloads.

```powershell
.\scripts\Server\Exchange\Initialize-ExchangeServer.ps1 -LocalInstall -ExchangeVersion SE-CU1 `
  -DomainName 'corp.example.com' -OrganizationName 'Contoso' -ExchangeMediaPath 'D:\Setup.exe'
```

Local Install restores the previous timeout after the Setup attempt, including a failed attempt. Restart after Setup exits to apply the
restored value. If Setup stops or times out, check `C:\ExchangeSetupLogs\ExchangeSetup.log` before retrying. Preserve Setup recovery
markers.

If you cancel between staging and Local Install or terminate the script, check `HKLM:\SYSTEM\CurrentControlSet\Control` on the Mailbox
server. The `WinkitExchangeServiceTimeout` value records the prior `ServicesPipeTimeout` in milliseconds (or `absent`) followed by a pipe
and the startup event record ID. If an administrator changed the timeout, reconcile the values before continuing. Otherwise, when abandoning
the install, restore the original DWORD or remove it if originally absent, then remove the backup and restart.

After a successful installation and restart, return to the management computer and verify with the same parameters.

```powershell
.\scripts\Server\Exchange\Initialize-ExchangeServer.ps1 @remote -Phase Verify
```

## Check a domain controller or Exchange server

Run these checks from the [installed toolkit](#open-the-installed-toolkit). Use an account with WinRM access and permission to read the
target's services and event logs. The domain controller needs AD PowerShell tools and `dcdiag`. For a Mailbox server, use a domain computer
that can resolve the server's full DNS name and connect to its Exchange PowerShell endpoint with Kerberos. The account needs permission to
run `Get-ExchangeServer` and `Get-MailboxDatabase`.

Replace the example hostnames and enter your domain credentials when prompted.

```powershell
$credential = Get-Credential
$dc = .\scripts\Server\ADDS\Test-ADController.ps1 -Server dc01.corp.example.com -Credential $credential -PassThru
$dc.diagnostics | Where-Object Status -ne Pass | Format-Table -Wrap

$mail = .\scripts\Server\Exchange\Test-ExchangeServer.ps1 -Server ex01.corp.example.com -Credential $credential -PassThru
$mail.diagnostics | Where-Object Status -in Warn, Fail | Format-Table -Wrap
```

Both scripts emit one JSON record by default. Use `-PassThru` for an object as above or append records with
`-OutputPath "$HOME\server-health.jsonl"`. Check `$LASTEXITCODE` immediately after each call. A failure returns 1. Both `pass` and `warn`
return 0, so check the report's `status` for warnings. Use `-DryRun` to run the built-in checks without appending files or running external
Health Checker software.

- **AD** checks services, directory levels, role owners, replication failures, SYSVOL, NETLOGON, the time source and recent errors. The DNS
  test checks record registration. A local clock source or unrecognized `dcdiag` output warrants review.
- **Exchange** checks Mailbox services, server identity, role, version and database mount state. Stopped optional manual or disabled
  services are skipped. A missing or unconfirmed database raises a warning. Use `-Mode ManagementTools` on a tools computer to check the
  management snap-in, local disks, time source and recent Exchange errors. Test mail delivery separately.
- **Optional Mailbox report**. With `-IncludeHealthChecker`, the management computer downloads
  [Microsoft's Health Checker](https://microsoft.github.io/CSS-Exchange/Diagnostics/HealthChecker/), verifies its signature and copies it to
  the server. Use local administrator and Organization Management rights. Review the files listed in the result. A successful run confirms
  report generation. Explicit CVE findings in the text report produce a warning. Other recommendations still need manual review. If the wait
  expires, check the reported directory before retrying.

If Health Checker cannot open Exchange PowerShell from WinRM, sign in directly to the Mailbox server as an authorized administrator. In an
elevated console, open the installed toolkit there. Substitute the verified script path from the failure details or the location of your own
signed Microsoft copy. This command runs only Health Checker in a new report directory. It verifies the signature again and leaves the
source file in place.

```powershell
.\scripts\Server\Exchange\Test-ExchangeServer.ps1 -LocalHealthCheckerPath 'D:\Audit\HealthChecker.ps1' -PassThru
```

## Back up and restore DHCP

Run these commands from the installed winkit directory in an elevated PowerShell session with the DHCP Server tools installed. Set the
server name and create an export directory accessible to your account. The export includes every scope by default. Use `-ScopeId` to select
individual IPv4 scopes and `-Leases` to include their active leases.

```powershell
$server = 'dhcp01'
$file = 'D:\Backups\DHCP\configuration.xml'
.\scripts\Server\DHCP\Export-DHCP.ps1 -ComputerName $server -OutputPath $file -Leases
```

For a restore, specify a backup directory on the target DHCP server. The first command previews a single-scope restore. The second performs
it using the same parameters.

```powershell
$restore = @{
  ComputerName = $server
  InputPath    = $file
  BackupPath   = 'C:\DHCP\PreRestore'
  ScopeId      = '192.0.2.0'
  Leases       = $true
}
.\scripts\Server\DHCP\Import-DHCP.ps1 @restore -WhatIf
.\scripts\Server\DHCP\Import-DHCP.ps1 @restore -Confirm
```
