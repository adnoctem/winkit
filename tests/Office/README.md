# winkit Outlook integration testing

The `tests/Office` directory holds the winkit testing solution for the `scripts/Office` scripts. Two tiers exist:

| Tier            | Command                      | Needs Outlook               | Coverage                                                                                            |
| --------------- | ---------------------------- | --------------------------- | --------------------------------------------------------------------------------------------------- |
| 0 - logic       | `.\winkit.ps1 test`          | no                          | Script conventions and mocked behavior, including Office migration and Outlook safety checks.       |
| 1 - integration | `.\winkit.ps1 test -Outlook` | yes (classic 2007 or later) | Fixture generation, deduplication, archiving, and a repair preview against disposable scratch PSTs. |

## Tier 0

```powershell
.\winkit.ps1 init   # installs the pinned modules, including Pester 5.5
.\winkit.ps1 test
```

The offline suite feeds seeded messages through the compiled Substrate Message-ID parser and the optimizer using in-memory folders. It
checks preview, duplicate moves, a second pass, and concurrent report creation. No Outlook profile is opened.

`OutlookLab.Tests.ps1` uses simulated identities, sessions, stores and temporary files. It checks refusal before attachment, profile and
store changes during a run, explicit target selection after a module reload, archive ownership and safe cleanup. It needs no local
inventory.

The Office suite requires AdNoctem.Substrate.PowerShell 0.5.4, including ODT identity validation, archive append, repair metadata and PST
lifetime helpers. Its module tests cover standard identities, the Outlook 2007 MAPI fallback, search folders, exact path selection, and
ancestor exclusions. winkit tests cover implicit German/renamed Inbox selection, explicit literal names and store roots, failure before
mutation for missing identities or excluded ancestors, grouped inclusion switches, archive attachment, and JSON reports. Append checks cover
existing and missing files, attachment ownership, source-store rejection, destination folder conflicts, successive passes, path preservation
and flattening, previews, and partial failures. Repair checks cover targeted and interactive launches, long paths, local-storage validation,
locked files, and process results. Subject reporting checks cover null, empty, whitespace-only, and nonblank subjects in JSON and CSV
without changing source messages. Report-order checks cover `NewToOld`, `OldToNew`, and default received-date ordering, stable ties, undated
failures, CSV/log/output consistency, and unchanged duplicate selection. `OutlookBackup.Tests.ps1` covers profile discovery with mocked COM
objects and real temporary-file copies, locks, hashes, collision handling, previews, and conflicting parameter sets. These checks never open
Outlook.

`OutlookAutomationProxy.cs` supplies public CLR members over the mutable in-memory fixtures for the published compiled planner and PST
lifetime helpers. PowerShell-only NoteProperty/ScriptMethod objects are used at script boundaries; they are not passed directly to C#
reflection. Caller-scope mocks provide synthetic identity evidence to the fixture, not replacements for internal module discovery.

`OfficeDeployment.Tests.ps1` covers the Install, Remove, and Switch wrappers: mode validation, ordered/default/automatic locales, module
dispatch, preview and confirmation forwarding, recovery scope, preparation results, and exit codes. Deployment commands are mocked; these
tests never invoke ODT. AdNoctem.Substrate.PowerShell owns tests for native deployment behavior and inventory/media verification. The
wrapper tests require exactly AdNoctem.Substrate.PowerShell 0.5.4, including its Office and PST lifetime APIs.

OutlookCheckpoint.Tests.ps1 covers explicit and discovered files, user identity, previews, locked/missing sources, OST selection, settings,
registry-export failures, manifest hashes, and preserved prior checkpoints using synthetic files and mocked Office/native APIs.

## Tier 1 - integration suite

### Requirements on the test machine

- Classic Outlook 2007 or later. Run from x64 PowerShell, including when Outlook is 32-bit. Outlook 2007 is 32-bit only; use ordinary
  Outlook object-model fixtures rather than in-process Redemption/MAPI injection on that installation.
- The pinned modules must be available in that PowerShell host and user session. Substrate requires x64 Windows PowerShell 5.1 or PowerShell
  7 on x64 Windows.
- Optional [Redemption](https://www.dimastr.com/redemption/) transport-header and backdated `ReceivedTime` injection requires x64 Outlook
  and x64 Redemption with the supported x64 host; check licensing for your use. Object-model writes are best-effort, and fixture persistence
  must be verified.
- An interactive, local standard Windows user dedicated to this lab. An administrator with a filtered token is also refused.
- Exactly one already running classic Outlook process, in the same Windows session as the test shell. The profile must have zero accounts
  and exactly one local, disposable default PST. If the installed Outlook version cannot supply this evidence, stop here.

### Pin a disposable test profile

Prefer an isolated test VM. On a shared workstation use a separate Windows sign-in with no access to production data. Close other Outlook
sessions first. Keep personal profiles, mailboxes and exports out of the lab. These checks protect against accidental selection and do not
isolate untrusted users, add-ins or scripts. A live run must inspect the current session to reject an unexpected profile.

1. In the dedicated Windows account, prepare an accountless classic Outlook profile. Put its only PST directly under
   `%USERPROFILE%\WinkitOutlookLab` on a fixed local drive. Use a simple name such as `baseline.pst` and avoid links and junctions.
2. Copy [outlook.example.psd1](outlook.example.psd1) to `tests/Office/outlook.local.psd1`. The latter is ignored by Git. Supply the PC name
   from `hostname` and the standard user's SID from `whoami /user`. Keep the file local and credential-free.
3. Independently confirm the disposable profile name, default PST path and full hexadecimal StoreID. In the **lab profile only**, if the
   Outlook VBA Immediate window is available, inspect `? Application.Session.CurrentProfileName`, `? Application.Session.Accounts.Count`,
   `? Application.Session.Stores.Count`, `? Application.Session.DefaultStore.FilePath` and `? Application.Session.DefaultStore.StoreID`.
   Expect zero accounts and one store. Record the exact profile name, absolute path and full ID in the inventory. Never enroll an unexpected
   store to make a failed check pass.

The static ID identifies the baseline. Each live run creates a separate source PST and records its own StoreID in memory after checking its
path. The suite never selects the baseline as a fixture target. If the baseline is recreated, independently verify its new identity.

### Running

```powershell
# From the repository root in x64 PowerShell. No Outlook connection or PST attachment.
.\winkit.ps1 test -Outlook -Plan

# Live integration only after manually opening the verified disposable profile.
.\winkit.ps1 test -Outlook
```

The plan checks inventory syntax, Windows identity and local filesystem metadata. It cannot verify the running profile, account count,
StoreID or archive behavior. The live suite uses the pinned Substrate manager with startup disabled and checks the session before attaching
a PST and on subsequent script connections. Leave Outlook and the test directory alone while it runs. The first failure skips remaining
tests in the integration file. Direct Pester discovery and ordinary `.\winkit.ps1 test` do not enable live tests.

### What the suite does

1. Attaches `scratch.pst` in a fresh `%USERPROFILE%\WinkitOutlookLab\run-<id>` directory and verifies its identity before naming it.
2. `New-TestOutlookMessage.ps1` generates 20 deterministic items (seed 42, 25% duplicate Message-IDs) into `WinkitTestData`.
3. `Optimize-Outlook.ps1` walks the store: asserts the 20 items are seen, a dry run flags exactly 5 duplicates, and the real run moves them
   to the review folder. Deduplication checks require AdNoctem.Substrate.PowerShell 0.5.4. The preview assertion skips when transport
   headers are unavailable; the move assertion still requires five actual moves, so missing headers can also cause a failure.
4. A second generation (seed 7) asserts deterministic Message-ID sequences.
5. `New-OutlookArchive.ps1` previews (no PST created), then copies the store into an archive PST. Its JSON reports are retained in the
   scratch directory; assertions read the per-message `Results` array through the returned summary's `ReportPath`. When fixture injection
   succeeds, it also verifies `StartDate`/`EndBefore` bounds select the seeded date window. A final `-Mode Move` run empties the source
   store into another PST. Copy and Move checks reopen their archives and compare actual mail counts with the source counts.
6. `Repair-OutlookDataFile.ps1` previews a ScanPST run against the archive (dry run only - the real tool opens its own UI).
7. Rechecks ownership before detaching, releases COM references and retains artifacts. On an identity mismatch a test PST may remain
   attached. Inspect the disposable profile manually before retrying. Remove artifacts only after closing Outlook and checking file locks.

Archive and optimizer calls explicitly use `-FolderName '' -Recurse` because their synthetic folders are under the scratch store root.
Normal script invocations default to Inbox alone. The suite does not automatically exercise profile shutdown or backup of real PST files.

### Interpreting results

- Passed assertions validate the tested environment and fixtures. They do not certify existing PST health, available capacity, or every
  Outlook configuration.
- Header/date-dependent tests skipped: required fixture properties could not be verified. Review generator warnings and `HeaderInjected`;
  complete missing checks with properly licensed Redemption or real dated mail in a disposable PST. A skip is not a pass.
- Repair preview skipped: no ScanPST executable was discovered. The suite does not perform an actual interactive repair.
- Failures: stop before production use. The failing `It` names the script and assertion; inspect retained PSTs and run the failing script
  manually against disposable data with `-DryRun -PassThru`. Complete the user guide's manual archive checks before production Move runs.

### Testing an old Outlook version

The floor is Outlook 2007. To validate:

1. Prepare an isolated Windows VM compatible with both Office 2007 and the required PowerShell host.
2. Use Windows PowerShell 5.1 (x64), then run `.\winkit.ps1 init` in that host to install the pinned modules.
3. Use the same inventory and isolation checks. Skip live testing if any required account or store property is unavailable.

### Extending

Add new `It` blocks following the existing patterns. Keep the order constraints in mind: the dedup assertions count store-wide results and
must run while only `WinkitTestData` exists. New scenarios should generate their fixtures into their own folder with their own seed.
