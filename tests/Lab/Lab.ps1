#Requires -Version 5.1

# Local Workstation helpers. This file is dot-sourced only by explicit lab runs and offline tests.
function Get-LabTarget {
  param (
    [hashtable]
    $Config,

    [switch]
    $Exchange,

    [switch]
    $MailFlow
  )

  if ($Config.Domain -notmatch '^[a-z0-9-]+(\.[a-z0-9-]+)*\.(internal|test)$' -or
    $Config.User -notmatch '^[a-z0-9-]+\\[a-z0-9._-]+$' -or
    $Config.Root -notmatch '^[a-z]:\\' -or $Config.Controllers.Count -lt 1) {
    throw 'Expected a local lab directory, a lab domain, a domain user and at least one controller.'
  }

  $nodes = @($Config.Controllers)
  if ($Exchange) {
    if (-not $Config.Exchange -or $Config.Organization -notmatch '^[a-z0-9 -]+$') {
      throw 'Missing Exchange configuration.'
    }
    $nodes += $Config.Exchange
  }
  if ($MailFlow -and (-not $Exchange -or $Config.Mailboxes.Count -ne 2 -or
      $Config.Mailboxes[0] -eq $Config.Mailboxes[1] -or
      @($Config.Mailboxes -notmatch '^flow-[a-z0-9-]+$').Count)) {
    throw 'Mail flow requires Exchange and two different flow- test mailboxes.'
  }

  $seen = @{}
  foreach ($node in $nodes) {
    if ($node.Name -notmatch '^[a-z0-9][a-z0-9-]{0,14}$' -or $node.Mac -notmatch '^([0-9a-f]{2}-){5}[0-9a-f]{2}$' -or
      $node.Ip -notmatch '^(10|192\.168|172\.(1[6-9]|2[0-9]|3[01]))\.' -or
      $node.Ip -ne ([ipaddress]$node.Ip).IPAddressToString) {
      throw 'Expected a computer name, a private IPv4 address and a MAC address.'
    }
    foreach ($value in $node.Name, $node.Mac, $node.Ip) {
      if ($seen[$value]) {
        throw "Duplicate lab identity: $value"
      }
      $seen[$value] = $true
    }

    $path = Join-Path $Config.Root "$($node.Name)\$($node.Name).vmx"
    $vmx = Get-Content -LiteralPath $path -ErrorAction Stop
    $adapters = @($vmx -match '^\s*ethernet\d+\.present\s*=\s*"true"')
    $mac = $node.Mac.Replace('-', ':')
    if ($adapters.Count -ne 1 -or $adapters[0] -notmatch '^\s*ethernet0\.' -or
      -not ($vmx -match '^\s*ethernet0\.connectionType\s*=\s*"hostonly"\s*$') -or
      -not ($vmx -match ('^\s*ethernet0\.address\s*=\s*"' + $mac + '"\s*$'))) {
      throw "Expected one host-only NIC with the configured static MAC on $path"
    }

    [pscustomobject]@{
      Name    = $node.Name
      IP      = $node.Ip
      MAC     = $node.Mac
      Path    = (Get-Item -LiteralPath $path).FullName
      Mailbox = $node.Name -eq $Config.Exchange.Name
    }
  }
}

function Invoke-LabVmrun {
  param (
    [string[]]
    $Arguments
  )

  $program = Join-Path ${env:ProgramFiles(x86)} 'VMware\VMware Workstation\vmrun.exe'
  $output = & $program -T ws @Arguments
  if ($LASTEXITCODE) {
    throw "VMware $($Arguments[0]) failed. $output"
  }
  $output
}

function Wait-LabCondition {
  param (
    [string]
    $Description,

    [scriptblock]
    $Probe,

    [int]
    $Minutes = 8
  )

  Write-Information "Waiting for $Description" -InformationAction Continue
  $timer = [Diagnostics.Stopwatch]::StartNew()
  $lastReason = ''
  do {
    $result = & $Probe
    if ($result -is [bool] -and $result) {
      return
    }
    if ($result -is [string] -and $result -ne $lastReason) {
      $lastReason = $result
      Write-Information "$Description pending. $lastReason" -InformationAction Continue
    }
    Start-Sleep -Seconds 10
  } while ($timer.Elapsed.TotalMinutes -lt $Minutes)
  throw "Timed out waiting for $Description. $lastReason"
}

function Connect-LabGuest {
  param (
    $Node,

    [string]
    $Domain,

    [pscredential]
    $Credential,

    [switch]
    $Workgroup
  )

  $route = Find-NetRoute -RemoteIPAddress $Node.IP | Where-Object DestinationPrefix
  if ($route.InterfaceAlias -notmatch 'VMnet1$' -or $route.NextHop -ne '0.0.0.0') {
    throw "Expected a direct VMnet1 route to $($Node.Name)."
  }

  # Confirm the VMware guest and its network neighbor before presenting a credential.
  $ports = @(5985)
  if (-not $Node.Mailbox -and -not $Workgroup) {
    # WinRM can listen before the directory can authenticate domain users.
    $ports += 53, 389, 9389
  }
  Wait-LabCondition "WinRM and role endpoints on $($Node.Name)" {
    foreach ($port in $ports) {
      $tcp = [Net.Sockets.TcpClient]::new()
      try {
        $null = $tcp.ConnectAsync($Node.IP, $port).Wait(2000)
        if (-not $tcp.Connected) {
          return $false
        }
      }
      catch {
        return $false
      }
      finally {
        $tcp.Dispose()
      }
    }
    return $true
  }
  $neighbor = Get-NetNeighbor -IPAddress $Node.IP -InterfaceIndex $route.InterfaceIndex
  if ($neighbor.LinkLayerAddress -ne $Node.MAC) {
    throw "Unexpected network neighbor for $($Node.Name)."
  }
  $options = New-PSSessionOption -OpenTimeout 20000 -OperationTimeout 300000
  $session = New-PSSession -ComputerName $Node.IP -Authentication Negotiate -Credential $Credential -SessionOption $options -ErrorAction Stop
  try {
    $identity = Invoke-Command -Session $session -ErrorAction Stop -ScriptBlock {
      $system = Get-CimInstance Win32_ComputerSystem
      [pscustomobject]@{
        Name   = $system.Name
        Mac    = @((Get-NetAdapter -Physical | Where-Object Status -EQ Up).MacAddress) -join ','
        Domain = $system.Domain
        Role   = $system.DomainRole
      }
    }
    $roles = if ($Workgroup) { 2 } elseif ($Node.Mailbox) { 3 } else { 4, 5 }
    if ($identity.Name -ne $Node.Name -or $identity.Mac -ne $Node.MAC -or
      $identity.Role -notin $roles -or (-not $Workgroup -and $identity.Domain -ne $Domain)) {
      throw "Guest identity or role mismatch on $($Node.Name)."
    }
    return $session
  }
  catch {
    Remove-PSSession -Session $session
    throw
  }
}

function Test-LabDirectory {
  param (
    [string[]]
    $Controllers,

    [string]
    $Domain
  )

  $ErrorActionPreference = 'Stop'
  $services = @(Get-Service -Name NTDS, ADWS, DNS, Netlogon | Where-Object Status -ne 'Running')
  if ($services.Count) {
    return "Stopped services: $($services.Name -join ', ')."
  }
  $directory = Get-ADDomain -Server localhost
  $forest = Get-ADForest -Server localhost
  $actual = @(Get-ADDomainController -Filter * -Server localhost)
  if ($directory.DNSRoot -ne $Domain -or $forest.Name -ne $Domain -or
    (Compare-Object $Controllers $actual.Name)) {
    throw 'Unexpected forest or controller list.'
  }

  $shares = @(Get-SmbShare | Where-Object Name -In 'SYSVOL', 'NETLOGON')
  $partners = @(Get-ADReplicationPartnerMetadata -Target $env:COMPUTERNAME -Partition * -PartnerType Inbound)
  $failures = @(Get-ADReplicationFailure -Target $env:COMPUTERNAME -Scope Server |
      Where-Object FailureCount -NE 0)
  $dns = @(Resolve-DnsName "_ldap._tcp.dc._msdcs.$Domain" -Type SRV -Server 127.0.0.1 -ErrorAction SilentlyContinue |
      Where-Object NameTarget |
      ForEach-Object { $_.NameTarget.TrimEnd('.') })
  $pending = @(
    if ($shares.Count -ne 2) {
      "Published shares: $($shares.Name -join ', ')"
    }
    foreach ($controller in $Controllers) {
      if ("$controller.$Domain" -notin $dns) {
        "Missing LDAP SRV record for $controller"
      }
    }
    foreach ($failure in $failures) {
      "Replication $($failure.FailureType) error $($failure.LastError), count $($failure.FailureCount), partner $($failure.Partner)"
    }
    foreach ($link in $partners) {
      if ($link.LastReplicationResult -ne 0 -or $link.ConsecutiveReplicationFailures -or -not $link.LastReplicationSuccess) {
        "Inbound $($link.Partition) result $($link.LastReplicationResult), failures $($link.ConsecutiveReplicationFailures)"
      }
    }
    if ($Controllers.Count -gt 1) {
      $partitions = @($partners.Partition | Sort-Object -Unique)
      $base = $directory.DistinguishedName
      foreach ($partition in $base, "CN=Configuration,$base", "CN=Schema,CN=Configuration,$base") {
        if ($partition -notin $partitions) {
          "Missing inbound partition $partition"
        }
      }
    }
  )
  if ($pending.Count) {
    return ($pending -join '; ')
  }
  return $true
}

function Assert-LabPhase {
  param (
    [object[]]
    $Results,

    [string[]]
    $Expected,

    [int]
    $ExitCode
  )

  $phases = @($Results | Where-Object Phase -ne 'reboot')
  $failed = @($Results | Where-Object { $_.success -isnot [bool] -or -not $_.success })
  if ($ExitCode -or $failed.Count -or -not $phases.Count -or
    ($phases.phase -join ',') -ne ($Expected -join ',')) {
    throw "Deployment failed or returned incomplete phases. Expected $($Expected -join ', ')."
  }
}
