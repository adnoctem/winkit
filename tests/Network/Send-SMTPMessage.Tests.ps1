#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Send-SMTPMessage' {
  BeforeAll {
    $script:SendScript = Join-Path $PSScriptRoot '..\..\scripts\Network\Send-SMTPMessage.ps1'
  }

  BeforeEach {
    $pickup = (New-Item -ItemType Directory -Path (Join-Path $TestDrive ([guid]::NewGuid().ToString('N')))).FullName
    $script:SendParams = @{
      SmtpServer = '127.0.0.1'
      Port       = 1
      From       = 'source@example.invalid'
      To         = 'recipient@example.invalid'
      Subject    = 'Test delivery'
      Body       = 'Plain message'
      Confirm    = $false
      PassThru   = $true
    }

    # Exercise the real message builder and MIME writer without opening a socket.
    Mock New-Object -ParameterFilter { $TypeName -eq 'System.Net.Mail.SmtpClient' } -MockWith {
      $client = [System.Net.Mail.SmtpClient]::new()
      $client.DeliveryMethod = [System.Net.Mail.SmtpDeliveryMethod]::SpecifiedPickupDirectory
      $client.PickupDirectoryLocation = $pickup
      $client
    }
  }

  It 'delivers to the primary recipient with <Case> omitted' -ForEach @(
    @{ Case = 'both optional lists' }
    @{
      Case   = 'Cc'
      Hidden = 'hidden@example.invalid'
    }
    @{
      Case = 'Bcc'
      Copy = 'copy@example.invalid'
    }
  ) {
    if ($Hidden) {
      $script:SendParams.Bcc = $Hidden
    }
    if ($Copy) {
      $script:SendParams.Cc = $Copy
    }

    $results = & $script:SendScript @SendParams
    $LASTEXITCODE | Should -Be 0
    ($results | Where-Object Action -eq 'Send').Status | Should -Be 'Completed'

    $files = @(Get-ChildItem -LiteralPath $pickup -Filter '*.eml')
    $files.Count | Should -Be 1
    $message = Get-Content -LiteralPath $files[0].FullName -Raw
    $message | Should -Match '(?m)^To: recipient@example\.invalid'
    $message | Should -Match 'Plain message'
    if ($Hidden) {
      $message | Should -Match '(?m)^X-Receiver: .*hidden@example\.invalid'
      $message | Should -Not -Match '(?m)^Bcc:'
      ($results | ConvertTo-Json) | Should -Not -Match 'hidden'
      ($results | Where-Object Action -eq 'Send').Acceptance | Should -Be 'Accepted'
    }
    if ($Copy) {
      $message | Should -Match '(?m)^Cc: copy@example\.invalid'
    }
  }

  It 'configures credentials and STARTTLS only on the confirmed client' {
    $client = [pscustomobject]@{
      EnableSsl   = $false
      Credentials = $null
      Timeout     = 0
      Submitted   = $false
    }
    $client | Add-Member ScriptMethod Send { $this.Submitted = $true }
    $client | Add-Member ScriptMethod Dispose { }
    $probeClient = $client
    Mock New-Object { $probeClient } -ParameterFilter { $TypeName -eq 'System.Net.Mail.SmtpClient' }
    $secret = [securestring]::new()
    try {
      $account = [pscredential]::new('sender@example.invalid', $secret)
      $preview = & $script:SendScript @SendParams -Bcc 'hidden@example.invalid' -Credential $account -Ssl -DryRun
      ($preview | ConvertTo-Json) | Should -Not -Match 'hidden|sender@'
      $client.Submitted | Should -BeFalse
      $sent = & $script:SendScript @SendParams -Credential $account -Ssl -TimeoutSeconds 10
      $client.Submitted | Should -BeTrue
      $client.Credentials.UserName | Should -Be 'sender@example.invalid'
      $client.EnableSsl | Should -BeTrue
      $client.Timeout | Should -Be 10000
      ($sent | ConvertTo-Json) | Should -Not -Match 'sender@'
    }
    finally {
      $secret.Dispose()
    }
  }

  It 'writes HTML and a literal attachment and releases the file' {
    $file = Join-Path $pickup 'audit[1].txt'
    [System.IO.File]::WriteAllText($file, 'Lab report')

    $results = & $script:SendScript @SendParams -BodyHtml '<p>Report</p>' -Attachments $file
    $LASTEXITCODE | Should -Be 0
    ($results | Where-Object Action -eq 'Send').Status | Should -Be 'Completed'

    $message = Get-ChildItem -LiteralPath $pickup -Filter '*.eml' | Get-Content -Raw
    $message | Should -Match 'text/html'
    $message | Should -Match 'audit\[1\]\.txt'
    $encoded = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes('Lab report'))
    $message | Should -Match ([regex]::Escape($encoded))
    $stream = [System.IO.File]::Open($file, 'Open', 'ReadWrite', 'None')
    $stream.Dispose()
  }

  It 'rejects <Case> during preview before opening an SMTP client' -ForEach @(
    @{ Case = 'invalid recipient' }
    @{ Case = 'missing body' }
    @{ Case = 'directory attachment' }
    @{ Case = 'missing file' }
  ) {
    switch ($Case) {
      'invalid recipient' {
        $script:SendParams.To = 'not an address'
      }
      'missing body' {
        $script:SendParams.Remove('Body')
      }
      'directory attachment' {
        $script:SendParams.Attachments = $pickup
      }
      'missing file' {
        $script:SendParams.Attachments = Join-Path $pickup 'missing.txt'
      }
    }

    $results = & $script:SendScript @SendParams -DryRun
    $LASTEXITCODE | Should -Be 1
    $failure = $results | Where-Object Status -eq 'Failed'
    $failure.Action | Should -Be 'Validate'
    $failure.Detail | Should -Not -BeNullOrEmpty
    Should -Invoke New-Object -ParameterFilter { $TypeName -eq 'System.Net.Mail.SmtpClient' } -Times 0 -Exactly
  }

  It 'skips delivery on a dry run' {
    $results = & $script:SendScript @SendParams -DryRun
    $LASTEXITCODE | Should -Be 0
    ($results | Where-Object Action -eq 'Send').Status | Should -Be 'Skipped'
    Should -Invoke New-Object -ParameterFilter { $TypeName -eq 'System.Net.Mail.SmtpClient' } -Times 0 -Exactly
  }
}

Describe 'SMTP relay responses' {
  BeforeAll {
    $script:SendScript = Join-Path $PSScriptRoot '..\..\scripts\Network\Send-SMTPMessage.ps1'
    if (-not ('TestSmtpRelay' -as [type])) {
      Add-Type -Path (Join-Path $PSScriptRoot 'TestSmtpRelay.cs')
    }
  }

  BeforeEach {
    $script:Parameters = @{
      SmtpServer     = '127.0.0.1'
      From           = 'source@example.invalid'
      To             = 'first@example.invalid'
      Bcc            = 'hidden@example.invalid'
      Subject        = 'Probe'
      Body           = 'Test'
      Confirm        = $false
      PassThru       = $true
      TimeoutSeconds = 5
    }
    $logRecords = [Collections.ArrayList]::new()
    Mock Write-OperationResultLog {
      $logRecords.AddRange(@($Results))
    }
  }

  It 'reports <Outcome> with <Accepted> accepted and <Rejected> refused' -ForEach @(
    @{ Outcome = 'Partial'; Accepted = 1; Rejected = 1 }
    @{ Outcome = 'Partial'; Accepted = 1; Rejected = 2 }
    @{ Outcome = 'Rejected'; Accepted = 0; Rejected = 2 }
    @{ Outcome = 'Rejected'; Accepted = 0; Rejected = 1 }
  ) {
    if ($Accepted + $Rejected -eq 1) {
      $script:Parameters.Remove('Bcc')
    }
    if ($Accepted + $Rejected -eq 3) {
      $script:Parameters.Cc = 'copy@example.invalid'
    }

    $relay = [TestSmtpRelay]::new($Accepted)
    try {
      $results = & $script:SendScript @Parameters -Port $relay.Port
      $LASTEXITCODE | Should -Be 1
      $send = $results | Where-Object Action -eq 'Send'
      $send.Status | Should -Be 'Failed'
      $send.Acceptance | Should -Be $Outcome
      $send.AcceptedCount | Should -Be $Accepted
      $send.RejectedCount | Should -Be $Rejected
      $relay.Messages | Should -Be $Accepted
      $logRecords.Count | Should -BeGreaterThan 0
      ($logRecords | ConvertTo-Json) | Should -Not -Match 'hidden'
      if ($Accepted) {
        $send.Detail | Should -Match 'retrying'
      }
    }
    finally {
      $relay.Dispose()
    }
  }

  It 'leaves acceptance unknown if the relay drops the final DATA reply' {
    $relay = [TestSmtpRelay]::new(2)
    $relay.DropReply = $true
    try {
      $results = & $script:SendScript @Parameters -Port $relay.Port
      $LASTEXITCODE | Should -Be 1
      $send = $results | Where-Object Action -eq 'Send'
      $send.Acceptance | Should -Be 'Unknown'
      $send.Detail | Should -Match 'tracking'
      $relay.Messages | Should -Be 1
      ($logRecords | ConvertTo-Json) | Should -Not -Match 'hidden'
    }
    finally {
      $relay.Dispose()
    }
  }

  It 'fails closed when STARTTLS is unavailable' {
    $relay = [TestSmtpRelay]::new(2)
    try {
      $results = & $script:SendScript @Parameters -Port $relay.Port -Ssl
      $LASTEXITCODE | Should -Be 1
      ($results | Where-Object Action -eq 'Send').Acceptance | Should -Be 'Unknown'
      $relay.Recipients | Should -Be 0
      $relay.Messages | Should -Be 0
      ($results | ConvertTo-Json) | Should -Not -Match 'hidden'
    }
    finally {
      $relay.Dispose()
    }
  }

  It 'keeps a malformed blind address out of validation failures' {
    $script:Parameters.Bcc = 'hidden invalid address'
    $results = & $script:SendScript @Parameters -DryRun
    $LASTEXITCODE | Should -Be 1
    ($results | Where-Object Status -eq 'Failed').Target | Should -Be 'Bcc'
    ($results | ConvertTo-Json) | Should -Not -Match 'hidden'
  }
}
