#Requires -Version 5.1

<#
.SYNOPSIS
  Check an explicitly configured local Workstation forest and optional Exchange server.
.DESCRIPTION
  Uses an existing VMnet1 network, VMware Tools and working WinRM. Requires no CI credentials.
  Starts stopped guests only for this run and requests graceful shutdown in reverse order.
.PARAMETER Suite
  ActiveDirectory or Exchange. Both include domain controller checks.
.PARAMETER MailFlow
  Send two internal messages to configured test mailboxes and verify their delivery.
.PARAMETER Submission
  Prompt separately for each test sender and require STARTTLS on port 587.
.PARAMETER SenderCredential
  Optional pair of in-memory synthetic mailbox credentials for submission only.
  Their usernames must match the configured mailboxes. Otherwise prompt locally.
.PARAMETER DomainCredential
  Optional in-memory credential for the configured operator. Otherwise prompt locally.
.PARAMETER Plan
  Inspect local configuration without starting or contacting guests.
.EXAMPLE
  .\winkit.ps1 test -Lab -Suite Exchange -Plan
.NOTES
  Author: MVProwess
  License: MIT
  Interactive Windows developer host only. No SYSTEM or Server Core automation.
#>
[CmdletBinding()]
param (
  [ValidateSet('ActiveDirectory', 'Exchange')]
  [string]
  $Suite = 'ActiveDirectory',

  [switch]
  $MailFlow,

  [switch]
  $Submission,

  [pscredential[]]
  $SenderCredential,

  [pscredential]
  $DomainCredential,

  [switch]
  $Plan
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Lab.ps1')
$config = Import-PowerShellDataFile -LiteralPath (Join-Path $PSScriptRoot 'lab.local.psd1')
$targets = @(Get-LabTarget $config -Exchange:($Suite -eq 'Exchange') -MailFlow:$MailFlow)
if ($Submission -and -not $MailFlow) {
  throw 'Submission requires -MailFlow.'
}
if ($SenderCredential -and (-not $Submission -or $SenderCredential.Count -ne 2)) {
  throw 'Provide two sender credentials only with -Submission.'
}
if ($Submission -and $config.ContainsKey('SubmissionCertificateSha256') -and
  ($config.SubmissionCertificateSha256 -isnot [string] -or $config.SubmissionCertificateSha256 -notmatch '\A[0-9a-f]{64}\z')) {
  throw 'Expected a SHA-256 fingerprint for the lab SMTP certificate.'
}
if ($Plan) {
  $targets
  return
}

$repo = (Get-Item "$PSScriptRoot\..\..").FullName
$pins = Import-PowerShellDataFile -LiteralPath "$repo\requirements.psd1"
$moduleName = 'AdNoctem.Substrate.PowerShell'
$module = Import-Module $moduleName -RequiredVersion $pins[$moduleName] -PassThru -ErrorAction Stop
$running = @(Invoke-LabVmrun -Arguments list)
if ($DomainCredential) {
  if ($DomainCredential.UserName -ne $config.User) {
    throw 'Expected the configured lab operator.'
  }
  $password = $DomainCredential.Password.Copy()
}
else {
  $password = Read-Host "Current password for $($config.User) on $($config.Domain)" -AsSecureString
}
if (-not $password.Length) {
  throw 'Lab sign-in cancelled.'
}
$credential = [pscredential]::new($config.User, $password)
$senders = @{}
if ($Submission) {
  foreach ($mailbox in $config.Mailboxes) {
    $address = "$mailbox@$($config.Domain)"
    if ($SenderCredential) {
      $account = @($SenderCredential | Where-Object UserName -EQ $address)
      if ($account.Count -ne 1) {
        throw 'Sender credentials must match the two configured addresses.'
      }
      $secret = $account[0].Password.Copy()
    }
    else {
      $secret = Read-Host "Lab SMTP password for $address" -AsSecureString
    }
    if (-not $secret.Length) {
      throw 'Lab submission cancelled.'
    }
    $senders[$address] = [pscredential]::new($address, $secret)
  }
}

$id = [guid]::NewGuid().ToString('N')
$output = Join-Path $repo "build\lab\$id"
$null = New-Item -ItemType Directory -Path $output
Write-Information "Lab evidence in $output" -InformationAction Continue
$started = [Collections.Generic.Stack[string]]::new()
$sessions = @{}
$stage = $null
$payload = $null
$controllers = @($config.Controllers.Name)
$summary = [ordered]@{
  Suite         = $Suite
  Submission    = [bool]$Submission
  MailFlow      = [bool]$MailFlow
  Guests        = $targets.Name
  Substrate     = $pins[$moduleName]
  Started       = (Get-Date).ToUniversalTime().ToString('o')
  Passed        = $false
  CleanupErrors = @()
}

try {
  foreach ($target in $targets) {
    if ($target.Path -notin $running) {
      Write-Information "Starting $($target.Name)" -InformationAction Continue
      $null = Invoke-LabVmrun -Arguments @('start', $target.Path, 'nogui')
      $started.Push($target.Path)
    }

    # Boot all controllers before waiting for replication or starting Exchange.
    if ($target.Name -eq $controllers[-1]) {
      foreach ($dc in $targets | Where-Object { -not $_.Mailbox }) {
        $sessions[$dc.Name] = Connect-LabGuest $dc $config.Domain $credential
      }
      foreach ($name in $controllers) {
        $session = $sessions[$name]
        # Allow one normal topology check after a cold start.
        Wait-LabCondition "AD services, DNS and replication on $name" -Minutes 17 {
          $state = Invoke-Command -Session $session -ArgumentList $controllers, $config.Domain -ScriptBlock ${function:Test-LabDirectory}
          $report = Join-Path $output "$name-replication.txt"
          if ($state -is [string] -and $state -match 'Replication|Inbound' -and -not (Test-Path -LiteralPath $report)) {
            # Include application partitions and the link cache in the first failure report.
            Invoke-Command -Session $session -ScriptBlock {
              & repadmin.exe /showrepl localhost
              & repadmin.exe /failcache localhost
            } | Set-Content -LiteralPath $report -Encoding UTF8
          }
          return $state
        }
        $options = @{
          Server     = ($targets | Where-Object Name -EQ $name).IP
          Credential = $credential
          OutputPath = "$output\$name.jsonl"
          PassThru   = $true
        }
        $health = & "$repo\scripts\Server\ADDS\Test-ADController.ps1" @options
        if ($LASTEXITCODE -or $health.success -ne $true -or -not $health.diagnostics) {
          throw "AD checks failed on $name."
        }
        Write-Information "$name health $($health.status)" -InformationAction Continue
      }
    }

    if ($target.Mailbox) {
      $mx = Connect-LabGuest $target $config.Domain $credential
      $sessions[$target.Name] = $mx
      Wait-LabCondition 'Exchange services and domain trust' {
        Invoke-Command -Session $mx -ScriptBlock {
          $names = @(
            'MSExchangeADTopology'
            'MSExchangeIS'
            'MSExchangeTransport'
            'MSExchangeFrontEndTransport'
            'MSExchangeDelivery'
            'MSExchangeSubmission'
            'MSExchangeMailboxAssistants'
            'MSExchangeRepl'
            'MSExchangeRPC'
            'MSExchangeDagMgmt'
            'W3SVC'
          )
          $pending = @(Get-Service -Name $names -ErrorAction Stop | Where-Object Status -NE 'Running')
          if ($pending.Count) {
            return "Waiting for services $($pending.Name -join ', ')."
          }
          if (-not (Test-ComputerSecureChannel)) {
            return 'Domain secure channel unavailable.'
          }
          return $true
        }
      } -Minutes 15

      $primary = $sessions[$controllers[0]]
      $stage = Invoke-Command -Session $primary -ScriptBlock {
        $dir = Join-Path $env:ProgramFiles "WinkitLab-$using:id"
        (New-Item -Path $dir -ItemType Directory -ErrorAction Stop).FullName
      }

      # Use a unique admin-owned folder and verify the archive before importing guest code.
      $payload = "$output\payload"
      $null = New-Item -ItemType Directory -Path "$payload\Modules\$moduleName", "$payload\Exchange", "$payload\lib"
      Copy-Item -LiteralPath $module.ModuleBase -Destination "$payload\Modules\$moduleName\$($module.Version)" -Recurse
      Copy-Item -LiteralPath "$repo\scripts\Server\Exchange\Test-ExchangeServer.ps1", "$repo\scripts\Server\Exchange\Initialize-ExchangeServer.ps1" -Destination "$payload\Exchange"
      Copy-Item -LiteralPath "$repo\scripts\Server\lib\ServerHealth.ps1" -Destination "$payload\lib"
      Copy-Item -LiteralPath "$repo\scripts\Network\Send-SMTPMessage.ps1" -Destination $payload
      if ($Submission) {
        Copy-Item -LiteralPath "$PSScriptRoot\LabSubmission.cs" -Destination $payload
      }
      Add-Type -AssemblyName System.IO.Compression.FileSystem
      [IO.Compression.ZipFile]::CreateFromDirectory($payload, "$output\payload.zip")
      $hash = (Get-FileHash -LiteralPath "$output\payload.zip").Hash
      $summary.PayloadSha256 = $hash
      Copy-Item -LiteralPath "$output\payload.zip" -Destination $stage -ToSession $primary
      $arguments = @($stage, $hash, $config, $credential, [bool]$MailFlow, $id, $senders, [bool]$Submission)
      # A separate process releases loaded assemblies before staging cleanup.
      $worker = New-PSSession -ComputerName $targets[0].IP -Credential $credential
      try {
        $evidence = Invoke-Command -Session $worker -FilePath "$PSScriptRoot\Exchange.ps1" -ArgumentList $arguments
      }
      finally {
        Remove-PSSession -Session $worker
      }
      $evidence | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath "$output\Exchange.json" -Encoding UTF8
      if ($evidence.Passed -ne $true) {
        throw 'Exchange validation failed. Inspect Exchange.json.'
      }
    }
  }
  $summary.Passed = $true
}
catch {
  $summary.FailedAt = "$($_.InvocationInfo.ScriptName) line $($_.InvocationInfo.ScriptLineNumber)"
  $summary.ErrorId = $_.FullyQualifiedErrorId
  Write-Warning "Lab check stopped at $($summary.FailedAt) ($($summary.ErrorId))."
  throw
}
finally {
  if ($stage) {
    try {
      Invoke-Command -Session $primary -ScriptBlock {
        $Directory = $using:stage
        $expected = Join-Path $env:ProgramFiles "WinkitLab-$using:id"
        if ($Directory -ne $expected -or (Resolve-Path -LiteralPath $Directory).Path -ne $expected) {
          throw 'Unexpected staging path.'
        }
        Remove-Item -LiteralPath $Directory -Recurse -Force -ErrorAction Stop
      }
    }
    catch {
      $summary.CleanupErrors += "Check guest folder $stage"
    }
  }
  if ($payload) {
    try {
      $expected = Join-Path $repo "build\lab\$id"
      if ((Resolve-Path -LiteralPath $output).Path -ne $expected) {
        throw 'Unexpected evidence directory.'
      }
      foreach ($name in 'payload', 'payload.zip') {
        $path = Join-Path $expected $name
        if (Test-Path -LiteralPath $path) {
          $item = Get-Item -LiteralPath $path -ErrorAction Stop
          if ($item.FullName -ne $path -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw 'Unexpected staging path.'
          }
          Remove-Item -LiteralPath $item.FullName -Recurse -Force -ErrorAction Stop
        }
      }
    }
    catch {
      $summary.CleanupErrors += "Check host staging files in $output"
    }
  }
  foreach ($session in $sessions.Values) {
    Remove-PSSession -Session $session -ErrorAction SilentlyContinue
  }
  while ($started.Count) {
    $path = $started.Pop()
    try {
      Write-Information "Stopping $path" -InformationAction Continue
      $null = Invoke-LabVmrun -Arguments @('stop', $path, 'soft')
      Wait-LabCondition "shutdown of $path" {
        $path -notin @(Invoke-LabVmrun -Arguments list)
      }
    }
    catch {
      $summary.CleanupErrors += "Check shutdown of $path"
    }
  }

  if ($summary.CleanupErrors) {
    $summary.Passed = $false
  }
  foreach ($account in $senders.Values) {
    $account.Password.Dispose()
  }
  $password.Dispose()
  $summary.Finished = (Get-Date).ToUniversalTime().ToString('o')
  $summary | ConvertTo-Json | Set-Content -LiteralPath "$output\summary.json" -Encoding UTF8
  if ($summary.CleanupErrors) {
    Write-Warning ($summary.CleanupErrors -join ', ')
  }
}
if ($summary.CleanupErrors) {
  throw 'Lab cleanup incomplete.'
}
Write-Output "Validation passed. Evidence in $output"
