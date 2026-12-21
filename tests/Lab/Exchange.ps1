#Requires -Version 5.1

# Runs inside the verified primary controller session so Exchange can use Kerberos.
[CmdletBinding()]
param (
  [string]
  $Stage,

  [string]
  $Hash,

  [hashtable]
  $Config,

  [pscredential]
  $Credential,

  [bool]
  $MailFlow,

  [string]
  $RunId,

  [hashtable]
  $Senders = @{},

  [bool]
  $Submission = $false
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$archive = Join-Path $Stage 'payload.zip'
if ((Get-FileHash -LiteralPath $archive).Hash -ne $Hash) {
  throw 'Staged lab payload hash mismatch.'
}
Expand-Archive -LiteralPath $archive -DestinationPath $Stage
$env:PSModulePath = "$Stage\Modules;$env:PSModulePath"
$env:TEMP = $Stage
$env:TMP = $Stage
$server = "$($Config.Exchange.Name).$($Config.Domain)"
$addresses = @((Resolve-DnsName $server -Type A).IPAddress)
if ($addresses.Count -ne 1 -or $addresses[0] -ne $Config.Exchange.Ip) {
  throw 'Exchange DNS identity mismatch.'
}

$evidence = [ordered]@{
  Passed   = $false
  Delivery = @()
}
$session = $null
try {
  $verify = @{
    Server            = $server
    Credential        = $Credential
    DomainName        = $Config.Domain
    OrganizationName  = $Config.Organization
    ExchangeVersion   = 'SE-CU1'
    # Verify does not access media or invoke Setup.
    ExchangeMediaPath = 'D:\Setup.exe'
    Mode              = 'Full'
    Phase             = 'Verify'
    OutputPath        = "$Stage\verify.jsonl"
  }
  Write-Information "Checking Exchange services and management on $server" -InformationAction Continue
  $null = & "$Stage\Exchange\Initialize-ExchangeServer.ps1" @verify
  $code = $LASTEXITCODE
  $evidence.Verify = Get-Content -LiteralPath $verify.OutputPath -Tail 1 | ConvertFrom-Json
  if ($code -or $evidence.Verify.phase -ne 'verify' -or $evidence.Verify.success -ne $true) {
    throw 'Exchange Verify failed.'
  }
  $evidence.Health = & "$Stage\Exchange\Test-ExchangeServer.ps1" -Server $server -Credential $Credential -PassThru
  $findings = $evidence.Health.diagnostics
  $passed = @($findings | Where-Object Status -EQ 'Pass')
  if ($LASTEXITCODE -or $evidence.Health.success -ne $true -or
    'ExchangeEndpoint' -notin $passed.Name -or 'MailboxDatabases' -notin $passed.Name) {
    throw 'Exchange health, management endpoint or database checks failed.'
  }

  if ($MailFlow) {
    $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$server/PowerShell/" -Authentication Kerberos -Credential $Credential
    $commands = 'Get-AcceptedDomain', 'Get-Mailbox', 'Get-MailboxFolderStatistics', 'Get-MessageTrackingLog'
    $null = Import-PSSession -Session $session -DisableNameChecking -CommandName $commands -AllowClobber
    $domains = @(Get-AcceptedDomain | Where-Object {
        [string]$_.DomainName -eq $Config.Domain -and [string]$_.DomainType -eq 'Authoritative'
      })
    if ($domains.Count -ne 1) {
      throw 'Expected an authoritative lab domain.'
    }

    function Get-LabInboxCount {
      param (
        [string]
        $Address
      )

      $folders = @(Get-MailboxFolderStatistics -Identity $Address -FolderScope Inbox | Where-Object FolderType -EQ 'Inbox')
      if ($folders.Count -ne 1) {
        throw 'Expected one Inbox.'
      }
      [int]$folders[0].ItemsInFolder
    }

    $counts = @{}
    $mailboxes = @($Config.Mailboxes | ForEach-Object { "$_@$($Config.Domain)" })
    foreach ($address in $mailboxes) {
      if ($Submission -and ($Senders.Count -ne 2 -or $Senders[$address] -isnot [pscredential] -or $Senders[$address].UserName -ne $address)) {
        throw 'Expected a separate submission credential for each synthetic sender.'
      }
      $mailbox = Get-Mailbox -Identity $address
      if ([string]$mailbox.PrimarySmtpAddress -ne $address -or $mailbox.ServerName -ne $Config.Exchange.Name -or
        $mailbox.ForwardingAddress -or $mailbox.ForwardingSmtpAddress) {
        throw 'Expected two local synthetic mailboxes without forwarding.'
      }
      $counts[$address] = Get-LabInboxCount $address
    }

    if ($Submission) {
      # Check the same endpoint from the same client before presenting either password.
      Add-Type -Path (Join-Path $Stage 'LabSubmission.cs') -ErrorAction Stop
      $probe = [LabSubmission]::new([string]$Config.SubmissionCertificateSha256)
      $evidence.Submission = [ordered]@{
        Server            = $server
        Port              = 587
        CertificateSha256 = $Config.SubmissionCertificateSha256
        Anonymous         = @()
      }
      foreach ($address in $mailboxes) {
        $protocol = $probe.CheckAnonymous($server, $address)
        $evidence.Submission.Anonymous += [pscustomobject]@{
          Sender   = $address
          Protocol = $protocol
          Response = 530
        }
      }
      Write-Information 'Both anonymous MAIL FROM commands were refused over STARTTLS.' -InformationAction Continue
    }

    $start = (Get-Date).AddMinutes(-1)
    foreach ($i in 0, 1) {
      $from = $mailboxes[$i]
      $to = $mailboxes[1 - $i]
      $params = @{
        From           = $from
        To             = $to
        SmtpServer     = $server
        Subject        = "Winkit-$RunId-$i"
        TimeoutSeconds = 30
        PassThru       = $true
        Confirm        = $false
      }
      if ($Submission) {
        $params.Credential = $Senders[$from]
        $params.Ssl = $true
        $params.Port = 587
      }
      if ($i -eq 0) {
        $params.Body = 'Synthetic internal mail flow test.'
      }
      else {
        $params.BodyHtml = '<p>Synthetic report attached.</p>'
        $params.Attachments = "$Stage\sample[$RunId].txt"
        [IO.File]::WriteAllText($params.Attachments, 'Synthetic attachment.')
      }

      $scriptPath = Join-Path $Stage 'Send-SMTPMessage.ps1'
      $preview = & $scriptPath @params -DryRun
      if ($LASTEXITCODE -or ($preview | Where-Object Action -EQ Send).Status -ne 'Skipped') {
        throw 'SMTP preview failed.'
      }
      Write-Information "Preview skipped delivery. Sending $($params.Subject) to $to" -InformationAction Continue
      # Windows PowerShell SmtpClient uses the process-wide callback. This worker
      # has its own process. Restore the original policy before querying Exchange.
      if ($Submission) {
        $previous = [Net.ServicePointManager]::ServerCertificateValidationCallback
        $protocols = [Net.ServicePointManager]::SecurityProtocol
        try {
          [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
          [Net.ServicePointManager]::ServerCertificateValidationCallback = $probe.Validator
          $sent = & $scriptPath @params
        }
        finally {
          [Net.ServicePointManager]::ServerCertificateValidationCallback = $previous
          [Net.ServicePointManager]::SecurityProtocol = $protocols
        }
      }
      else {
        $sent = & $scriptPath @params
      }
      $submissionResult = $sent | Where-Object Action -EQ Send
      if ($LASTEXITCODE -or $submissionResult.Acceptance -ne 'Accepted') {
        throw "Check tracking for $($params.Subject) before retrying."
      }

      $tracking = @{
        Server         = $Config.Exchange.Name
        Start          = $start
        EventId        = 'DELIVER'
        Recipients     = $to
        MessageSubject = $params.Subject
      }
      $deadline = (Get-Date).AddMinutes(3)
      do {
        Start-Sleep -Seconds 5
        $matchesFound = @(Get-MessageTrackingLog @tracking | Where-Object { $_.Sender -eq $from -and $_.MessageSubject -eq $params.Subject })
        $after = Get-LabInboxCount $to
      } until (($matchesFound.Count -and $after -gt $counts[$to]) -or (Get-Date) -ge $deadline)

      $evidence.Delivery += [pscustomobject]@{
        Subject        = $params.Subject
        Sender         = $from
        Recipient      = $to
        Preview        = ($preview | Where-Object Action -EQ Send).Status
        Acceptance     = $submissionResult.Acceptance
        MessageId      = @($matchesFound.MessageId)
        InboxBefore    = $counts[$to]
        InboxAfter     = $after
        HtmlAttachment = [bool]$i
        Deliveries     = $matchesFound.Count
        InboxDelta     = $after - $counts[$to]
      }
      if ($matchesFound.Count -ne 1 -or $after -ne ($counts[$to] + 1)) {
        throw 'Expected one delivery and one new Inbox item.'
      }
    }
  }
  $evidence.Passed = $true
}
catch {
  $evidence.Failure = $_.Exception.Message
}
finally {
  if ($session) {
    Remove-PSSession -Session $session
  }
}
[pscustomobject]$evidence
