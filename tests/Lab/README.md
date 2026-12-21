# Local VMware lab validation

Use these checks from a Windows checkout with VMware Workstation and the pinned dependencies. Normal `winkit.ps1 test` runs offline Pester
fixtures only. GitHub Actions never starts a guest. No lab test restores snapshots, installs a runner, or changes the host's network
settings.

## Operational checks

1. Copy [lab.example.psd1](lab.example.psd1) to `lab.local.psd1` in this directory. Both local inventories are ignored by Git. Keep
   credentials out of them. Use a dedicated test forest under `.internal` or `.test`.
2. Each VM must live at `Root\Name\Name.vmx`, have VMware Tools, a single host-only VMnet1 adapter with a fixed MAC, and a known private
   IPv4 address. Use a consistent powered-off checkpoint set for the whole forest. Never mix domain generations. Confirm no other lab uses
   these identities on VMnet1.
3. Configure WinRM on the guests in advance. The host needs access to those specific guests by IP. Leave the host outside the forest. The
   first controller must be able to resolve the Mailbox server, use its Kerberos management endpoint, and administer the lab.
4. Review the plan before starting a live check. Run one suite at a time from the repository root in an interactive x64 PowerShell session.

```powershell
.\winkit.ps1 test -Lab -Suite Exchange -Plan
.\winkit.ps1 test -Lab -Suite ActiveDirectory
.\winkit.ps1 test -Lab -Suite Exchange
```

The plan reads VMX files only. A live run prompts locally for the lab operator. It checks the host route and neighbor MAC before sign-in,
then checks guest identity, domain and role. Both controllers start before directory checks. The suite waits for directory services, DNS,
SYSVOL, NETLOGON and inbound replication, then runs `Test-ADController` on each controller. On cold starts, allow up to 17 minutes per
controller for topology changes to settle. A recent successful partition sync can coexist with a nonzero failure count on the link. The
suite reports pending checks and waits for both to clear. It never forces replication. Warnings are retained. The Exchange suite also waits
for domain trust and services on an installed SE CU1 server. It stages a hash-checked copy of the current scripts and pinned module on the
first controller, runs `Initialize-ExchangeServer -Phase Verify` and `Test-ExchangeServer`, and requires management and database checks.

### Internal mail flow

Provision two dedicated, local, non-forwarding mailboxes without redirect rules in the authoritative lab domain. Set `Mailboxes` to their
distinct local parts starting with `flow-`. Do not use shared or personal accounts. Only the following commands send messages.

```powershell
.\winkit.ps1 test -Lab -Suite Exchange -MailFlow
.\winkit.ps1 test -Lab -Suite Exchange -MailFlow -Submission
```

The first command uses the isolated relay on port 25. The second requires STARTTLS with TLS 1.2 and authenticated submission on port 587.
Enter each sender's password separately. Before sending, the suite opens a TLS connection for each sender without authenticating. It
requires the server to advertise AUTH and reject anonymous MAIL FROM with a 530 response. It never submits message data during these checks.

The default uses normal Windows certificate validation. For a self-signed lab certificate, obtain the SHA-256 fingerprint of the public
certificate independently from the Mailbox VM. Verify that the certificate covers the server's DNS name and is configured for SMTP. For
example, run this in the guest with the certificate's thumbprint.

```powershell
$thumbprint = Read-Host 'SMTP certificate thumbprint'
$cert = Get-Item -LiteralPath "Cert:\LocalMachine\My\$thumbprint"
$hash = [Security.Cryptography.SHA256]::Create()
try {
  [BitConverter]::ToString($hash.ComputeHash($cert.RawData)).Replace('-', '')
}
finally {
  $hash.Dispose()
}
```

Set `SubmissionCertificateSha256` in the local inventory to the resulting 64 hexadecimal characters. Never derive the trusted value from an
unauthenticated network probe. The isolated Windows PowerShell worker accepts only that certificate and still checks its name and validity.
It restores the TLS settings after each send. No certificate store or Exchange configuration is changed.

Each invocation previews and sends one plain-text message and one HTML message in the opposite direction with a synthetic attachment. Checks
require one matching DELIVER event and a one-item Inbox increase per direction. The two messages remain for inspection. Check tracking
before rerunning a failed send. An accepted message can outlive a client timeout.

### Evidence and recovery

Review `build/lab/<run-id>/summary.json`, controller JSONL reports, and `Exchange.json` when applicable. Keep this directory private. When
replication blocks readiness, inspect the controller's `*-replication.txt` for the first observed partition and link status.

Guest staging is removed on exit. Only guests started by this run receive soft shutdown requests, in reverse order. A failed cleanup makes
the run fail. If the host process was interrupted, check guest power state and the exact run-specific directory under
`C:\Program Files\WinkitLab-<run-id>` on the first controller. Review the evidence before removing any files.

## Deployment regressions

Use separate disposable VMs and a matched set of cold snapshots. Copy the example to `lab.deployment.psd1`, configure the disposable
inventory, and set `Disposable = $true` at the top level. The ordinary operational suite never reads this file. Review targets and take
snapshots manually. Run the scripts without `-Apply` for plans. With `-Apply` each operation asks for confirmation.

### Replica or migration

Start the two isolated servers manually. The first must be the only controller in a single-domain forest. The second must be a named
workgroup server using that controller for DNS. Run on the Workstation host. Choose **one** scenario per clean baseline.

```powershell
.\tests\Lab\Invoke-ReplicaRegression.ps1
.\tests\Lab\Invoke-ReplicaRegression.ps1 -Migration
```

Adding `-Apply` joins, restarts and promotes the second server in one invocation of `Add-ADController`. **Migration also transfers all five
FSMO roles and demotes the original controller.** Supply the domain and local credentials and the requested recovery passwords locally. The
check requires successful phase envelopes, validates controller membership and migration role ownership, then checks the new controller's
health. It leaves guests running. Restore disposable guests as a coordinated set before another run.

### Exchange SE CU1

Use an isolated, domain-joined Desktop Experience guest before Exchange installation. Bring the checkout, deployment inventory and exact
module version into the guest. Mount independently trusted SE CU1 media (Setup 15.2.2956.4). Make prerequisites available before the run.
Sign in locally with the configured elevated domain operator. Run in Windows PowerShell inside that VM. The following loop previews the
sequence.

```powershell
foreach ($step in 'Validate', 'Prerequisites', 'Prepare', 'Install', 'Verify') {
  .\tests\Lab\Invoke-ExchangeRegression.ps1 -Step $step
}
```

Run each step separately with `-Apply`, check its new JSONL report and honor restart requests before continuing. Prerequisites uses
`-PrerequisitesOnly -ExtendServiceTimeout`. **Prepare changes the forest schema.** Prepare and Install also require `-AcceptLabTerms` and
invoke Setup with diagnostic sharing off. Use the local domain sign-in again after each restart. After Install, restart the Mailbox guest
before Verify. If interrupted, inspect the service timeout and Exchange setup state before deciding on recovery. Never retry a failed setup
automatically. Validate the installed server and internal delivery using the operational suite after creating the test mailboxes.
