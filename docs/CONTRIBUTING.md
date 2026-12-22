# Ad Noctem Collective - `winkit` Repository Contributing Guidelines

Contributions are welcome via GitHub's Pull Requests. This document outlines the process to help get your contribution accepted.

## ⚒️ Building

The project uses the `winkit.ps1` launcher script in the repository root to drive all development workflows. No external build tools (Make,
CMake, etc.) are required — only PowerShell and the launcher script.

Use x64 Windows PowerShell 5.1 or PowerShell 7 on x64 Windows. Before running anything else, initialize the project. This downloads the
exact PowerShell module versions declared in [`requirements.psd1`](../requirements.psd1):

```pwsh
.\winkit.ps1 init
```

Additional aliases recognised for this command are `initialize`, `setup`, and `bootstrap`.

Substrate 0.x releases may change APIs. Adopt a new version by updating `requirements.psd1`, every script's `RequiredVersion` declaration
and import, and the matching tests and documentation together. The dependency updater reports available Substrate releases but leaves its
pin unchanged for this coordinated review. A newer installed version does not satisfy an exact pin.

The launcher maps short, familiar command names to the scripts located in the [`tools/`](../tools) directory:

| Command  | Aliases                            | Target                 | Purpose                                             |
| -------- | ---------------------------------- | ---------------------- | --------------------------------------------------- |
| `init`   | `initialize`, `setup`, `bootstrap` | `tools/initialize.ps1` | Install required PowerShell modules                 |
| `format` | `fmt`, `fix`                       | `tools/format.ps1`     | Format all PowerShell sources with PSScriptAnalyzer |
| `lint`   | `check`, `analyze`                 | `tools/lint.ps1`       | Run PSScriptAnalyzer rule checks                    |
| `build`  | `bundle`, `package`                | `tools/build.ps1`      | Create distribution archives                        |

Any arguments supplied after the command are forwarded directly to the underlying script. For example, `.\winkit.ps1 format -Check` is
equivalent to running `.\tools\format.ps1 -Check`.

### Source Formatting

Format all PowerShell sources in the repository in place:

```pwsh
.\winkit.ps1 format
```

To check formatting without modifying files, suitable for CI jobs and pre-commit hooks:

```pwsh
.\winkit.ps1 format -Check
```

The formatter delegates whitespace, brace, indentation, and casing rules entirely to PSScriptAnalyzer via
[`PSScriptAnalyzerSettings.psd1`](../PSScriptAnalyzerSettings.psd1) and performs no repository-specific post-processing beyond encoding and
line-ending normalization on write.

Output defaults to:

- **Encoding**: UTF-8 with BOM (required for reliable parsing under Windows PowerShell 5.1). The standalone web installer `dist/install.ps1`
  is ASCII-only UTF-8 without BOM so `irm | iex` can parse downloaded text; the formatter preserves this exception
- **Line endings**: CRLF
- **Indentation**: 2 spaces
- **Excluded directories**: `.git`, `.idea`, `build`, `secrets` (unless `-IncludeSecrets` is supplied)

To limit the scope, pass explicit paths:

```pwsh
.\winkit.ps1 format -Path ./lib,./scripts
```

### PowerShell readability and structure

The formatter enforces mechanical consistency. Authors must also structure scripts so an operator can follow the sequence and review each
state-changing step. These conventions apply to executable scripts and their local helper functions; a formatting pass alone does not
enforce them.

Keep the `#Requires` directives together at the start of the file, followed by comment-based help, binding attributes and parameters,
`Import-Module`, initialization, helper functions, and the main workflow. Preserve the repository's script requirements in
[AGENTS.md](AGENTS.md#script-conventions-non-negotiable), including PowerShell 5.0-compatible syntax, AdNoctem.Substrate.PowerShell imports,
preview support, and structured results. `winkit.ps1` remains the intentional exception to using `CmdletBinding`, because it forwards
arguments.

#### Parameters and collections

Place attributes, the type, and the parameter name/default on separate lines. Separate parameters with one blank line, including helper
parameters. Expand long `ValidateSet` values and arrays to one item per line. Keep short literal arrays readable on one line when they do
not hide the structure of the parameter block.

```powershell
[CmdletBinding(SupportsShouldProcess = $true)]
param (
  [Parameter(Mandatory = $true)]
  [ValidateSet('Check', 'Prepare', 'Migrate')]
  [string]
  $Mode,

  [string]
  $SourcePath,

  [switch]
  $DryRun,

  [switch]
  $PassThru
)
```

#### Statements and workflow

- Write one statement per line. Do not join assignments, method calls, cleanup, or error handling with semicolons.
- Use multiline blocks for operational conditions, loops, and `try`/`catch`/`finally`. Keep short pipeline predicates and selectors inline
  when their purpose is immediately clear, such as `Where-Object { $_.Status -eq 'Failed' }`.
- Use blank lines to separate meaningful steps: input normalization, preflight checks, confirmation, mutation, verification, and results.
  Keep related assignments together. Do not insert a blank line after every statement or directly inside every brace.
- Use concise section comments to identify substantial workflow phases or groups of helpers. Explain intent and safety boundaries rather
  than narrating obvious syntax. Add separator lines where they help navigate a long script.
- Expand XML construction and other object-building code into individual calls. Expand multi-property hashtables and result objects to one
  property per line; let the formatter align the assignments.
- Wrap complex Boolean conditions after operators and pipelines after `|`, using PowerShell 5.0-compatible continuation. Prefer splatting
  for long reusable argument sets, or aligned backtick continuations for a single call. Never put whitespace after a continuation backtick.

```powershell
if ($DryRun) {
  $WhatIfPreference = $true
}

# Record the verified installation separately from its activation status.
$_property = @{
  Activation     = $_activation
  RebootRequired = $_reboot
  Inventory      = $_inventory
}

Add-OperationResult `
  -Results $_results `
  -Target $TargetProductId `
  -Action Install `
  -Status Completed `
  -Property $_property
```

Use [Switch-OfficeVersion.ps1](../scripts/Office/Switch-OfficeVersion.ps1),
[New-OutlookArchive.ps1](../scripts/Office/New-OutlookArchive.ps1), [Optimize-Outlook.ps1](../scripts/Office/Optimize-Outlook.ps1), and
[New-TestOutlookMessage.ps1](../scripts/Office/New-TestOutlookMessage.ps1) as layout references. Older compact code does not override these
conventions. After formatting, review the grouping and control flow manually. Layout refactors must preserve behavior, confirmation and
preview boundaries, cleanup, and compatibility; run the existing tests appropriate to the affected scripts.

### Documentation placement

Keep repository-wide project and contributor documentation in `docs/`. User documentation lives in `docs/www/<Area>/`, with an area
`README.md` overview and topic-centered guides grouping adjacent tasks. For example, the [Office overview](www/Office/README.md) links to
installation/removal, migration, recovery, archival, and backup/repair topics. Keep `scripts/<Area>/README.md` as the source reader's
concise script catalogue, linking into those topics rather than duplicating them.

Assume users installed winkit with the `dist` installer, which handles dependencies. User examples run from the installed directory and must
not require Git, development initialization, or a test suite. Define their inputs, use writable report/data locations outside the managed
installation, and link shared requirements. Prefer succinct explanations with generous copyable examples over long prose or a page per
script. Contributor setup, automated testing, scratch profiles, and fixture generation belong in this guide or alongside tests; users'
manual backup, rehearsal, and acceptance steps remain in user documentation. Use relative links between documentation pages.

User documentation describes current requirements, behavior, examples, operational limits, and recovery. Do not include sketches,
implementation-change narratives, review-machine details, or historical test-run reports. When consolidating guides, compare every source
section against its destination, retain unique operational information and useful references, correct claims against the current code, and
update incoming links before removing redundant files.

### Linting

Run PSScriptAnalyzer against all PowerShell sources under the repository root (the `lib` and `scripts` directories, the `tools/` scripts,
and `winkit.ps1`). The `.git`, `.idea`, `build`, and `secrets` directories are excluded by default:

```pwsh
.\winkit.ps1 lint
```

Target specific files or directories:

```pwsh
.\winkit.ps1 lint -Path ./scripts/Privacy,./scripts/Interface
```

The linter exits with code `1` when any analyzer findings remain, making it suitable for CI and pre-commit usage. Findings are printed as a
table listing the rule name, severity, file, line, and message.

### Building Distribution Archives

Build the deployment archives with the scripts, launchers, resources, installer, dependency manifest and license:

```pwsh
.\winkit.ps1 build
```

By default, both a `.zip` and a `.tar.gz` archive are written to the `build/` directory. Existing archives with the same names are
overwritten.

Build only a specific format:

```pwsh
.\winkit.ps1 build -Format Zip
```

Override the output directory or archive base name:

```pwsh
.\winkit.ps1 build -OutputDirectory C:\Temp -Name winkit-vm-test
```

### Pre-Commit Hooks

The repository ships a pre-configured [`.pre-commit-config.yaml`](../.pre-commit-config.yaml) that runs formatting and linting checks
automatically before each commit. After installing [pre-commit](https://pre-commit.com/), activate the hooks from the repository root:

```pwsh
pre-commit install
```

The hooks invoke `.\winkit.ps1 format -Check` and `.\winkit.ps1 lint` with zero additional configuration beyond having run
`.\winkit.ps1 init` to install the module dependencies.

### Running Tests

CI runs the offline Pester suite in Windows PowerShell 5.1 and PowerShell 7. Host-specific suites can skip unsupported cases. See
[local VMware lab validation](../tests/Lab/README.md) for opt-in AD, Exchange and deployment checks.

Run the offline Pester suite from the repository root.

```pwsh
.\winkit.ps1 test
```

Run a specific test file:

```pwsh
$requirements = Import-PowerShellDataFile .\requirements.psd1
Import-Module Pester -RequiredVersion $requirements.Pester
Invoke-Pester -Path .\tests\Office\OfficeDeployment.Tests.ps1
```

Tests use the exact Pester version in `requirements.psd1`, installed automatically with `.\winkit.ps1 init`. The test runner exits with the
number of failed tests as its exit code, making it suitable for CI pipelines.

#### Office and Outlook validation

Run these checks from a source checkout, not an installer-managed copy. The user guides under `docs/www/` describe installed-toolkit
workflows; development initialization, mocked tests, scratch integration suites, and fixture generation belong here or alongside tests.

Ordinary Outlook COM automation can use a 64-bit host with 32-bit Outlook. Optional Redemption/MAPI fixture injection requires matching x64
PowerShell, Redemption, and Outlook architecture. The Substrate dependency does not support a 32-bit PowerShell host; use ordinary Outlook
object-model fixtures with 32-bit Outlook and verify that the required headers and dates persisted.

Run `.\winkit.ps1 test` for logic and mocked safety tests without Outlook. Outlook regression tests cover collection mutation, transfer
failures, date boundaries, store selection, preview behavior, excluded subtrees, repair launch modes, argument quoting, and locks. Transport
Message-ID parsing belongs to AdNoctem.Substrate.PowerShell and is tested in that module's repository. Real Office deployment and activation
require a recoverable workstation.

Office deployment wrapper tests cover mode validation, locale forwarding, confirmation/previews, recovery routing, and module result/exit
propagation. Native deployment, inventory, and media-verification tests belong to AdNoctem.Substrate.PowerShell; wrapper tests never execute
ODT.

The optional `.\winkit.ps1 test -Outlook` suite generates deterministic subjects, Message-IDs, dates, and seeded duplicates in its scratch
store. Archive checks reopen output PSTs and compare actual mail counts. These tests require the intended Outlook installation; logic tests
alone cannot establish real COM compatibility, available PST capacity, fixture-property persistence, or archive integrity. See the
[Outlook integration testing guide](../tests/Office/README.md) for profile setup, assertions, retained artifacts, and requirements.

From the repository root in the intended PowerShell host:

```powershell
.\winkit.ps1 init
.\winkit.ps1 test -Outlook -Plan
.\winkit.ps1 test -Outlook
```

Before planning, configure the Git-ignored `tests/Office/outlook.local.psd1` from the example in that directory. The plan checks local
identity and paths without connecting to Outlook. For the live run, manually open only the pinned accountless profile in the dedicated
standard Windows account. Its sole store must be the configured disposable default PST. The suite verifies the session, attaches a fresh
scratch store and retains `%USERPROFILE%\WinkitOutlookLab\run-<id>` for inspection. Stop on failure and investigate any skipped checks.

#### Generate Outlook test messages

`New-TestOutlookMessage.ps1` creates deterministic synthetic messages in `WinkitTestData` by default. It does not send email. Use a
dedicated test profile or store; rerunning creates additional messages rather than replacing earlier test data.

```powershell
$messages = @{
  Count            = 20
  Seed             = 42
  DuplicateRatio   = 0.25
  StoreName        = 'Test Mail'
  TargetFolderName = 'WinkitTestData'
}

.\scripts\Office\New-TestOutlookMessage.ps1 @messages -DryRun
.\scripts\Office\New-TestOutlookMessage.ps1 @messages -UseRedemption -PassThru
```

`-DuplicateRatio` controls the fraction of items reusing an earlier Message-ID. Optional `-StartDate` and `-EndDate` bound synthetic
received times. Native Outlook transport-header and received-time writes are best-effort. For reliable Message-ID and backdated-time
injection, install the Redemption component and use `-UseRedemption`; this mode fails if `Redemption.RDOSession` is not registered. Check
header-injection results before using the messages to validate deduplication.

Successful fixture injection requires both the header and received-time writes; inspect `HeaderInjected` and verify persistence in the test
store. Redemption reuses Outlook's MAPI session rather than selecting another profile. Check
[Redemption's licensing](https://www.dimastr.com/redemption/) for your use; do not generate fixtures in a production mail store.

The generator writes only to its explicit target folder; archive/deduplication folder-selection controls do not apply. It refuses elevated
sessions unless IgnoreAdministrator deliberately matches the Outlook user's elevated session, including in previews. Progress shows counts
and clears on exit. Sort NewToOld (default) or OldToNew orders operation logs and per-message output by planned received dates, not actual
injection order. Equal dates are stable and undated records follow dated ones; validate the persisted received times before relying on them.

## ℹ️ Commit Message Format

This specification is inspired by and supersedes the **AngularJS commit message format**.

We have very precise rules over how our Git commit messages must be formatted. This format leads to **easier to read commit history**.

Each commit message consists of a **header**, a **body**, and a **footer**.

```text
<header>
<BLANK LINE>
<body>
<BLANK LINE>
<footer>
```

The `header` is mandatory and must conform to the [Commit Message Header](#commit-header) format.

The `body` is mandatory for all commits except for those of type "docs". When the body is present it must be at least 20 characters long and
must conform to the [Commit Message Body](#commit-body) format.

The `footer` is optional. The [Commit Message Footer](#commit-footer) format describes what the footer is used for and the structure it must
have.

### <a name="commit-header"></a>Commit Message Header

```text
<type>(<scope>): <short summary>
  │       │             │
  │       │             └─⫸ Summary in present tense. Not capitalized. No period at the end.
  │       │
  │       └─⫸ Commit Scope: lib|scripts|tools|config|docs
  │
  └─⫸ Commit Type: build|ci|docs|feat|fix|perf|refactor|test|chore
```

The `<type>` and `<summary>` fields are mandatory, the `(<scope>)` field is optional.

#### Type

Must be one of the following:

- **feat**: New features
- **fix**: Bugfixes
- **docs**: Documentation changes
- **refactor**: Code changes which neither add features nor fix bugs
- **test**: Adding tests or improving upon existing tests
- **chore**: Miscellaneous maintenance tasks which can generally be ignored
- **build**: Changes or improvements to the build tool or to the project's dependencies (_supported Scopes_: `tools`)
- **ci**: Changes to CI configuration files and scripts (_supported Scopes_: `actions`)

#### Scopes

The following is the list of supported scopes:

- `lib` — Changes affecting the library module (`lib/`)
- `scripts` — Changes to executable scripts (`scripts/`)
- `tools` — Changes to development tooling (`tools/`)
- `config` — Changes to configuration files (`.editorconfig`, `.gitattributes`, `.pre-commit-config.yaml`, etc.)
- `docs` — Documentation changes (`README.md`, `docs/`, `CONTRIBUTING.md`)

#### Summary

Use the summary field to provide a succinct description of the change:

- use the imperative, present tense: "change" not "changed" nor "changes"
- don't capitalize the first letter
- no dot (.) at the end

#### <a name="commit-body"></a>Commit Message Body

Just as in the summary, use the imperative, present tense: "fix" not "fixed" nor "fixes".

Explain the motivation for the change in the commit message body. This commit message should explain _why_ you are making the change. You
can include a comparison of the previous behavior with the new behavior in order to illustrate the impact of the change.

#### <a name="commit-footer"></a>Commit Message Footer

The footer can contain information about breaking changes and deprecations and is also the place to reference GitHub issues, Jira tickets,
and other PRs that this commit closes or is related to. For example:

```text
BREAKING CHANGE: <breaking change summary>
<BLANK LINE>
<breaking change description + migration instructions>
<BLANK LINE>
<BLANK LINE>
Fixes #<issue number>
```

or

```text
DEPRECATED: <what is deprecated>
<BLANK LINE>
<deprecation description + recommended update path>
<BLANK LINE>
<BLANK LINE>
Closes #<pr number>
```

Breaking Change section should start with the phrase "BREAKING CHANGE: " followed by a summary of the breaking change, a blank line, and a
detailed description of the breaking change that also includes migration instructions.

Similarly, a Deprecation section should start with "DEPRECATED: " followed by a short description of what is deprecated, a blank line, and a
detailed description of the deprecation that also mentions the recommended update path.

#### Revert commits

If the commit reverts a previous commit, it should begin with `revert:`, followed by the header of the reverted commit.

The content of the commit message body should contain:

- information about the SHA of the commit being reverted in the following format: `This reverts commit <SHA>`,
- a clear description of the reason for reverting the commit message.

## ✅ How to Contribute

1. Fork this repository, develop, and test your changes
2. Run `.\winkit.ps1 format` and `.\winkit.ps1 lint` to ensure your changes pass all checks
3. Add your GitHub username to the [`AUTHORS`](../.github/AUTHORS) and [`CODEOWNERS`](../.github/CODEOWNERS) files
4. Submit a pull request

_**NOTE**_: In order to make testing and merging of PRs easier, please submit changes to unrelated areas of the repository in separate PRs.

### Technical Requirements

- Must target Windows PowerShell 5.1 or PowerShell 7 on x64 Windows (runtime consumers include `#Requires -Version 5.1` or a higher
  requirement)
- Must pass `.\winkit.ps1 format -Check` with no formatting drift
- Must pass `.\winkit.ps1 lint` with zero PSScriptAnalyzer findings
- Scripts under `scripts/` must include comment-based help (`.SYNOPSIS`, `.DESCRIPTION`, `.PARAMETER`, `.EXAMPLE`)
- Library functions under `lib/` must include comment-based help where the function is public-facing

### Parameter Naming

The same concept must use the same parameter name in every script. Before adding a parameter, grep for the name you have in mind and follow
what comparable scripts already do — an operator should be able to guess a parameter from another script without reading the help.

| Purpose                                                                        | Name                                             |
| ------------------------------------------------------------------------------ | ------------------------------------------------ |
| The single thing a script acts on                                              | `-Path`                                          |
| One of several distinct inputs                                                 | `-SourcePath`, `-DatabasePath`, `-BackupPath`, … |
| A file or folder the script **generates** (reports, archives, build artifacts) | `-OutputPath`                                    |
| Where existing files are **copied or moved** to                                | `-Destination`                                   |

Never invent a suffix variant of a name already in use: `-DestinationFolder`, `-DestinationPath` and `-TargetFolder` all mean
`-Destination`. Whether a value is absolute or relative does not change the name — say which one it is in `.PARAMETER` instead. Switches
follow the same rule: `-DryRun` previews, `-PassThru` returns results, `-Force` overrides a safety check.

A few scripts predate this rule: `Office/New-OutlookArchive.ps1` (`-SourceFolder`, `-DestinationParent`),
`Office/New-TestOutlookMessage.ps1` (`-TargetFolderName`) and `Policy/Export-LocalPolicy.ps1` (`-Path` for an output file). Renaming a
parameter breaks callers and scheduled tasks, so align them only as part of a deliberate breaking change.

### Versioning

Winkit releases follow [SemVer](https://semver.org/). Semantic-release selects the version from conventional commits. Use `fix` for a patch,
`feat` for a minor release, and a breaking-change footer with migration instructions for an incompatible change.

Shared module code ships from the Substrate repository. When adopting a release, update the exact pin in `requirements.psd1`, the script
requirements and imports, and their test fixtures together.
