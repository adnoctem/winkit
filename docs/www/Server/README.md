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
and run Exchange Setup. Prepare checks directory access before installing prerequisites or launching Setup. After successful preparation,
resume provisioning on the Mailbox server with `-Phase Install -Finish`.
[Microsoft's preparation requirements](https://learn.microsoft.com/en-us/exchange/plan-and-deploy/prepare-ad-and-domains)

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
