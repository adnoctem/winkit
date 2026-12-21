#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Local lab boundaries' {
  BeforeAll {
    . (Join-Path $PSScriptRoot 'Lab.ps1')
  }

  BeforeEach {
    $config = Import-PowerShellDataFile -LiteralPath "$PSScriptRoot\lab.example.psd1"
    $config.Root = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
    foreach ($node in @($config.Controllers) + $config.Exchange) {
      $dir = Join-Path $config.Root $node.Name
      $null = New-Item -Path $dir -ItemType Directory
      $file = Join-Path $dir "$($node.Name).vmx"
      @(
        'ethernet0.present = "TRUE"'
        'ethernet0.connectionType = "hostonly"'
        'ethernet0.address = "' + $node.Mac.Replace('-', ':') + '"'
      ) | Set-Content -LiteralPath $file
    }
  }

  It 'selects only the controllers by default and puts the mailbox last on request' {
    $directory = @(Get-LabTarget $config)
    $directory.Name | Should -Be $config.Controllers.Name
    $all = @(Get-LabTarget $config -Exchange -MailFlow)
    $all.Count | Should -Be 3
    $all[-1].Name | Should -Be $config.Exchange.Name
    $all[-1].Mailbox | Should -BeTrue
  }

  It 'rejects <Case> before any guest is started' -ForEach @(
    @{ Case = 'non-lab domain' }
    @{ Case = 'public address' }
    @{ Case = 'duplicate IP' }
    @{ Case = 'duplicate name' }
    @{ Case = 'unexpected MAC' }
    @{ Case = 'second NIC' }
    @{ Case = 'bridged NIC' }
    @{ Case = 'external recipient' }
    @{ Case = 'same mailbox' }
    @{ Case = 'unlisted path' }
  ) {
    switch ($Case) {
      'non-lab domain' { $config.Domain = 'corp.example.com' }
      'public address' { $config.Exchange.Ip = '203.0.113.1' }
      'duplicate IP' { $config.Exchange.Ip = $config.Controllers[0].Ip }
      'duplicate name' { $config.Exchange.Name = $config.Controllers[1].Name }
      'unexpected MAC' { $config.Exchange.Mac = '00-50-56-00-12-34' }
      'second NIC' { Add-Content -LiteralPath $file -Value 'ethernet1.present = "true"' }
      'bridged NIC' {
        $contents = [IO.File]::ReadAllText($file)
        [IO.File]::WriteAllText($file, $contents.Replace('hostonly', 'bridged'))
      }
      'external recipient' { $config.Mailboxes[1] = 'flow-me@elsewhere.invalid' }
      'same mailbox' { $config.Mailboxes[1] = $config.Mailboxes[0] }
      'unlisted path' { $config.Controllers[0].Name = '..\other' }
    }
    { Get-LabTarget $config -Exchange -MailFlow } | Should -Throw
  }

  It 'rejects a mail send without an Exchange suite' {
    { Get-LabTarget $config -MailFlow } | Should -Throw '*requires Exchange*'
  }

  It 'checks the complete one-shot migration sequence including reboot outcomes' {
    $expected = 'validate', 'join', 'promote', 'verify', 'fsmo', 'demote'
    $sequence = 'validate', 'reboot', 'join', 'promote', 'verify', 'fsmo', 'demote'
    $rows = foreach ($phase in $sequence) {
      [pscustomobject]@{
        Phase   = $phase
        Success = $true
      }
    }
    { Assert-LabPhase $rows $expected 0 } | Should -Not -Throw
    { Assert-LabPhase $rows $expected 1 } | Should -Throw
    { Assert-LabPhase $rows[0..5] $expected 0 } | Should -Throw
    $rows[1].Success = $false
    { Assert-LabPhase $rows $expected 0 } | Should -Throw
  }

  It 'refuses a missing or ambiguous deployment result' {
    { Assert-LabPhase @() 'verify' 0 } | Should -Throw
    $bad = [pscustomobject]@{
      Phase   = 'verify'
      Success = 'false'
    }
    { Assert-LabPhase @($bad) 'verify' 0 } | Should -Throw
  }

  It 'checks LDAP records on the local DNS server and reports stale inbound replication' {
    Mock Get-Service { [pscustomobject]@{ Status = 'Running' } }
    Mock Get-ADDomain {
      [pscustomobject]@{
        DNSRoot           = 'winkit.test'
        DistinguishedName = 'DC=winkit,DC=test'
      }
    }
    Mock Get-ADForest { [pscustomobject]@{ Name = 'winkit.test' } }
    Mock Get-ADDomainController {
      [pscustomobject]@{ Name = 'LAB-DC01' }
      [pscustomobject]@{ Name = 'LAB-DC02' }
    }
    Mock Get-SmbShare {
      [pscustomobject]@{ Name = 'SYSVOL' }
      [pscustomobject]@{ Name = 'NETLOGON' }
    }
    Mock Resolve-DnsName {
      [pscustomobject]@{ NameTarget = 'lab-dc01.winkit.test.' }
      [pscustomobject]@{ NameTarget = 'lab-dc02.winkit.test' }
    }
    $links = foreach ($prefix in '', 'CN=Configuration,', 'CN=Schema,CN=Configuration,') {
      [pscustomobject]@{
        Partition                      = $prefix + 'DC=winkit,DC=test'
        LastReplicationSuccess         = Get-Date
        LastReplicationResult          = 0
        ConsecutiveReplicationFailures = 0
      }
    }
    Mock Get-ADReplicationPartnerMetadata { $links }
    $record = [pscustomobject]@{
      FailureType  = 'Connection'
      FailureCount = 0
      LastError    = 8524
      Partner      = 'LAB-DC02'
    }
    Mock Get-ADReplicationFailure { $record }
    Test-LabDirectory $config.Controllers.Name $config.Domain | Should -BeExactly $true
    Should -Invoke Resolve-DnsName -Times 1 -ParameterFilter { $Server -eq '127.0.0.1' }
    $record.FailureCount = 3
    Test-LabDirectory $config.Controllers.Name $config.Domain | Should -Match 'Connection error 8524, count 3'
    $record.FailureCount = 0
    $links[2].LastReplicationResult = 8524
    Test-LabDirectory $config.Controllers.Name $config.Domain | Should -Match 'CN=Schema.*8524'
    $links[2].Partition = 'DC=DomainDnsZones,DC=winkit,DC=test'
    $links[2].LastReplicationResult = 0
    Test-LabDirectory $config.Controllers.Name $config.Domain | Should -Match 'Missing inbound partition CN=Schema'
  }

  It 'waits for a true result even when a pending reason is available' {
    Mock Start-Sleep {}
    $responses = [Collections.Queue]::new()
    $responses.Enqueue('Inbound failure 8524')
    $responses.Enqueue($true)
    Wait-LabCondition 'replication' { $responses.Dequeue() }
    Should -Invoke Start-Sleep -Times 1
  }

  It 'keeps deployment previews away from VMware, credentials and Setup' {
    $location = Join-Path $config.Root 'scripts'
    $null = New-Item -Path $location -ItemType Directory
    foreach ($name in 'Lab.ps1', 'Invoke-ReplicaRegression.ps1', 'Invoke-ExchangeRegression.ps1') {
      Copy-Item -LiteralPath "$PSScriptRoot\$name" -Destination $location
    }
    $example = [IO.File]::ReadAllText("$PSScriptRoot\lab.example.psd1")
    $configPath = (Import-PowerShellDataFile -LiteralPath "$PSScriptRoot\lab.example.psd1").Root
    $inventory = $example.Replace($configPath, $config.Root.Replace("'", "''"))
    $inventory = $inventory.Insert($inventory.IndexOf('@{') + 2, "`n  Disposable = `$true`n")
    Set-Content -LiteralPath "$location\lab.deployment.psd1" -Value $inventory
    Mock Get-Credential { throw 'Unexpected sign-in' }
    Mock Get-CimInstance { throw 'Unexpected guest check' }
    & "$location\Invoke-ReplicaRegression.ps1" -Migration | Should -Match 'fsmo, demote'
    & "$location\Invoke-ReplicaRegression.ps1" -Migration -Apply -WhatIf
    foreach ($step in 'Validate', 'Prerequisites', 'Prepare', 'Install', 'Verify') {
      & "$location\Invoke-ExchangeRegression.ps1" -Step $step | Should -Match $step
      & "$location\Invoke-ExchangeRegression.ps1" -Step $step -Apply -WhatIf
    }
    Should -Invoke Get-Credential -Times 0
    Should -Invoke Get-CimInstance -Times 0
  }

  It 'never polls again on a hard failure' {
    Mock Start-Sleep { throw 'Unexpected retry' }
    { Wait-LabCondition 'test' { throw 'Identity mismatch' } } | Should -Throw '*Identity mismatch*'
    Should -Invoke Start-Sleep -Times 0
  }
}

Describe 'Isolated SMTP submission certificate checks' {
  BeforeAll {
    if (-not ('LabSubmission' -as [type])) {
      Add-Type -Path (Join-Path $PSScriptRoot 'LabSubmission.cs') -ErrorAction Stop
    }
    $key = [Security.Cryptography.RSACng]::new(2048)
    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
      'CN=mail.example.invalid',
      $key,
      [Security.Cryptography.HashAlgorithmName]::SHA256,
      [Security.Cryptography.RSASignaturePadding]::Pkcs1
    )
    $now = [DateTimeOffset]::Now
    $leaf = $request.CreateSelfSigned($now.AddMinutes(-2), $now.AddDays(1))
    $script:labExpired = $request.CreateSelfSigned($now.AddDays(-2), $now.AddDays(-1))
    $chain = [Security.Cryptography.X509Certificates.X509Chain]::new()
    $chain.ChainPolicy.RevocationMode = 'NoCheck'
    $null = $chain.Build($leaf)
    $hash = [Security.Cryptography.SHA256]::Create()
    $script:labPin = [BitConverter]::ToString($hash.ComputeHash($leaf.RawData)).Replace('-', '')
    $script:labChainError = [Net.Security.SslPolicyErrors]::RemoteCertificateChainErrors
    $script:labNameError = [Net.Security.SslPolicyErrors]::RemoteCertificateNameMismatch
  }

  AfterAll {
    $chain.Dispose()
    $leaf.Dispose()
    $script:labExpired.Dispose()
    $key.Dispose()
    $hash.Dispose()
  }

  It 'retains normal certificate validation when no pin is configured' {
    $probe = [LabSubmission]::new('')
    $probe.Validate($null, $leaf, $chain, $script:labChainError) | Should -BeFalse
    $probe.Validate($null, $leaf, $chain, $script:labNameError) | Should -BeFalse
    $probe.Validate($null, $leaf, $chain, 'None') | Should -BeTrue
  }

  It 'allows only the specified self-signed leaf with an otherwise valid identity' {
    $probe = [LabSubmission]::new($script:labPin)
    $probe.Validate($null, $leaf, $chain, $script:labChainError) | Should -BeTrue
    $probe.Validate($null, $leaf, $chain, ($script:labChainError -bor $script:labNameError)) | Should -BeFalse
    $probe.Validate($null, $leaf, $null, $script:labChainError) | Should -BeFalse
    $wrong = [LabSubmission]::new('0' * 64)
    $wrong.Validate($null, $leaf, $chain, 'None') | Should -BeFalse
    $wrong.Validate($null, $leaf, $chain, $script:labChainError) | Should -BeFalse
  }

  It 'rejects expired certificates even with the exact fingerprint' {
    $oldPin = [BitConverter]::ToString($hash.ComputeHash($script:labExpired.RawData)).Replace('-', '')
    $probe = [LabSubmission]::new($oldPin)
    $probe.Validate($null, $script:labExpired, $chain, 'None') | Should -BeFalse
  }
}
