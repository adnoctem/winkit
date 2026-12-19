#Requires -Version 5.1

<#
.SYNOPSIS
  Shared WinRM inventory, diagnostics and JSON reporting for the AD and Exchange tests.
.DESCRIPTION
  Dot-source this library after loading Substrate. Only the inventory block runs
  on the target. It needs no winkit installation there.
#>

function Get-HealthFinding {
  param(
    [string]
    $Category,

    [string]
    $Name,

    [ValidateSet('Pass', 'Warn', 'Fail', 'Skipped')]
    [string]
    $Status,

    [string]
    $Detail
  )

  $fields = @{
    Category = $Category
    Name     = $Name
  }
  New-OperationResult -Target $Name -Source $Category -Action 'Test' -Status $Status -Detail $Detail -Property $fields |
    Select-Object Category, Name, Status, Detail
}

function Get-ServerHealthInventory {
  param(
    $Session,

    [string]
    $Role
  )

  $readInventory = {
    param(
      [string]
      $Role
    )

    $system = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
    $boot = (Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue).LastBootUpTime
    $logNames = @('Directory Service', 'DNS Server', 'DFS Replication')
    if ($Role -ne 'AD') {
      $logNames = @('Application')
    }

    $logs = foreach ($logName in $logNames) {
      $filter = @{
        LogName   = $logName
        Level     = 2
        StartTime = (Get-Date).AddHours(-24)
      }
      $problem = $null
      $events = @()
      try {
        $events = @(Get-WinEvent -FilterHashtable $filter -ErrorAction Stop |
            Where-Object { $Role -eq 'AD' -or $_.ProviderName -like '*Exchange*' })
      }
      catch {
        if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound,*') {
          $problem = $_.Exception.Message
        }
      }

      $afterBoot = $null
      if ($boot) {
        $afterBoot = @($events | Where-Object { $_.TimeCreated -ge $boot }).Count
      }
      [pscustomobject]@{
        SinceBoot = $afterBoot
        Name      = $logName
        Count     = $events.Count
        Latest    = @($events | Select-Object -First 3 | ForEach-Object { "$($_.ProviderName) $($_.Id)" })
        Problem   = $problem
      }
    }

    $timeSource = $null
    $timeError = $null
    try {
      $timeSource = (& w32tm.exe /query /source 2>&1 | Out-String).Trim()
      if ($LASTEXITCODE -ne 0) {
        $timeError = "w32tm exited with code $LASTEXITCODE. $timeSource"
      }
    }
    catch {
      $timeError = $_.Exception.Message
    }

    # Query the target directly. A second connection to localhost loses credentials.
    $serviceError = $null
    $services = @()
    try {
      $services = @(Get-CimInstance Win32_Service -ErrorAction Stop |
          Where-Object { $_.Name -in 'NTDS', 'DNS', 'Netlogon', 'KDC', 'W32Time', 'DFSR', 'W3SVC' -or $_.Name -like 'MSExchange*' } |
          Select-Object Name, State, StartMode)
    }
    catch {
      $serviceError = $_.Exception.Message
    }

    [pscustomobject]@{
      Name         = $system.Name
      Fqdn         = "$($system.DNSHostName).$($system.Domain)"
      DomainRole   = $system.DomainRole
      Services     = $services
      ServiceError = $serviceError
      Logs         = @($logs)
      TimeSource   = $timeSource
      TimeError    = $timeError
    }
  }

  Invoke-Command -Session $Session -ScriptBlock $readInventory -ArgumentList $Role -ErrorAction Stop
}

function Get-ServerHealthFinding {
  param(
    $Inventory,

    [string]
    $Role
  )

  if (-not $Inventory.Name) {
    throw 'The target returned no computer identity.'
  }

  if ($Role -ne 'ManagementTools') {
    $required = @('NTDS', 'DNS', 'Netlogon', 'KDC', 'W32Time', 'DFSR')
    if ($Role -eq 'Full') {
      $required = @(
        'MSExchangeADTopology'
        'MSExchangeIS'
        'MSExchangeTransport'
        'MSExchangeFrontEndTransport'
        'MSExchangeMailboxAssistants'
        'MSExchangeRepl'
        'MSExchangeRPC'
        'MSExchangeDagMgmt'
        'W3SVC'
      )
    }

    if ($Inventory.ServiceError) {
      Get-HealthFinding Service Inventory Fail $Inventory.ServiceError
    }
    else {
      $services = @{}
      foreach ($service in $Inventory.Services) {
        $services[$service.Name] = $service
      }
      $names = $required
      if ($Role -eq 'Full') {
        $names += @($services.Keys | Where-Object { $_ -like 'MSExchange*' -and $_ -notin $required } | Sort-Object)
      }

      foreach ($name in $names) {
        $service = $services[$name]
        if (-not $service) {
          Get-HealthFinding Service $name Fail 'Missing'
          continue
        }

        $detail = "$($service.State) ($($service.StartMode))"
        if ($service.State -eq 'Running') {
          Get-HealthFinding Service $name Pass $detail
        }
        elseif ($name -notin $required -and $service.StartMode -in 'Manual', 'Disabled') {
          Get-HealthFinding Service $name Skipped $detail
        }
        else {
          Get-HealthFinding Service $name Fail $detail
        }
      }
    }
  }

  foreach ($log in $Inventory.Logs) {
    if ($log.Problem) {
      Get-HealthFinding EventLog $log.Name Warn "Could not read the event log. $($log.Problem)"
    }
    elseif ($log.Count) {
      $detail = "$($log.Count) errors in the last 24 hours."
      if ($null -ne $log.SinceBoot) {
        $detail += " $($log.SinceBoot) of those occurred since startup."
      }
      Get-HealthFinding EventLog $log.Name Warn "$detail Latest providers and IDs include $($log.Latest -join ', ')."
    }
    else {
      Get-HealthFinding EventLog $log.Name Pass 'No matching error events in the last 24 hours.'
    }
  }
  if (-not $Inventory.Logs) {
    Get-HealthFinding EventLog Inventory Warn 'No event log results returned.'
  }

  if ($Inventory.TimeError) {
    Get-HealthFinding Time W32Time Warn $Inventory.TimeError
  }
  elseif ([string]::IsNullOrWhiteSpace($Inventory.TimeSource)) {
    Get-HealthFinding Time W32Time Warn 'No time source reported.'
  }
  elseif ($Inventory.TimeSource -match '^(Local CMOS Clock|Free-running System Clock)$') {
    Get-HealthFinding Time W32Time Warn $Inventory.TimeSource
  }
  else {
    Get-HealthFinding Time W32Time Pass $Inventory.TimeSource
  }
}

function Invoke-ServerHealthCheck {
  param(
    [string]
    $Server,

    [pscredential]
    $Credential,

    [int]
    $OperationTimeoutMinutes,

    [ValidateSet('AD', 'Full', 'ManagementTools')]
    [string]
    $Role,

    [scriptblock]
    $Probe
  )

  $started = [datetime]::UtcNow
  $session = $null
  $step = 'Session'
  $problem = $null
  $diagnostics = [System.Collections.Generic.List[object]]::new()
  try {
    $milliseconds = $OperationTimeoutMinutes * 60000
    $options = New-PSSessionOption -OperationTimeout $milliseconds -IdleTimeout $milliseconds
    $session = New-PSSession -ComputerName $Server -Credential $Credential -SessionOption $options -ErrorAction Stop
    if (-not $session) {
      throw 'WinRM returned no session.'
    }

    $step = 'Inventory'
    $inventory = Get-ServerHealthInventory -Session $session -Role $Role
    Get-ServerHealthFinding -Inventory $inventory -Role $Role | ForEach-Object { $diagnostics.Add($_) }
    $step = 'Diagnostics'
    $initialCount = $diagnostics.Count
    & $Probe $session $inventory | ForEach-Object {
      if (-not $_.Name -or $_.Status -notin 'Pass', 'Fail', 'Warn', 'Skipped') {
        throw 'A server-specific check returned an invalid result.'
      }
      $diagnostics.Add($_)
    }
    if ($diagnostics.Count -eq $initialCount) {
      throw 'The server-specific checks returned no results.'
    }
  }
  catch {
    $problem = $_.Exception.Message
    $diagnostics.Add((Get-HealthFinding $step $Server Fail $problem))
  }
  finally {
    if ($session) {
      # Release the session we opened even when the caller previewed report writes.
      Remove-PSSession -Session $session -WhatIf:$false -Confirm:$false -ErrorAction SilentlyContinue
    }
  }

  Get-ServerHealthReport -Server $Server -Started $started -Diagnostics $diagnostics.ToArray() -Problem $problem
}

function Get-ServerHealthReport {
  param(
    [string]
    $Server,

    [datetime]
    $Started,

    [object[]]
    $Diagnostics,

    $Problem
  )

  $status = 'pass'
  if ($Diagnostics.Status -contains 'Fail') {
    $status = 'fail'
  }
  elseif ($Diagnostics.Status -contains 'Warn') {
    $status = 'warn'
  }

  [pscustomobject][ordered]@{
    phase       = 'test'
    success     = $status -ne 'fail'
    status      = $status
    server      = $Server
    startedAt   = $Started.ToString('o')
    completedAt = [datetime]::UtcNow.ToString('o')
    diagnostics = $Diagnostics
    error       = $Problem
  }
}

function Write-ServerHealthReport {
  [CmdletBinding(SupportsShouldProcess = $true)]
  param(
    $Result,

    [string]
    $OutputPath,

    [switch]
    $PassThru
  )

  $json = $Result | ConvertTo-Json -Depth 6 -Compress
  if ($OutputPath -and $PSCmdlet.ShouldProcess($OutputPath, 'Append server health report')) {
    try {
      Add-Content -LiteralPath $OutputPath -Value $json -Encoding UTF8 -ErrorAction Stop
    }
    catch {
      $reason = $_.Exception.Message
      $Result.diagnostics += Get-HealthFinding Report OutputPath Fail $reason
      $Result.success = $false
      $Result.status = 'fail'
      if (-not $Result.error) {
        $Result.error = $reason
      }
      $json = $Result | ConvertTo-Json -Depth 6 -Compress
    }
  }

  if ($PassThru) {
    return $Result
  }
  $json
}
