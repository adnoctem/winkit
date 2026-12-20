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
    }
    if ($Copy) {
      $message | Should -Match '(?m)^Cc: copy@example\.invalid'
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
