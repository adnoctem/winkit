#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }

Describe 'Installed batch launchers' {
  BeforeAll {
    $launcherDirectory = Join-Path $TestDrive 'bin'
    $scriptDirectory = Join-Path $TestDrive 'scripts'
    $null = New-Item -ItemType Directory -Path $launcherDirectory, $scriptDirectory
    foreach ($launcher in Get-ChildItem (Join-Path $PSScriptRoot '../bin') -Filter '*.cmd') {
      # Only the elevation probe is substituted. cmd.exe handles real confirmation and arguments.
      $source = [IO.File]::ReadAllText($launcher.FullName).Replace('net session >nul', 'ver >nul')
      [IO.File]::WriteAllText((Join-Path $launcherDirectory $launcher.Name), $source)
    }

    foreach ($name in 'Invoke-Bootstrap', 'Invoke-InformationRetrieval', 'Invoke-Optimizer') {
      Set-Content -LiteralPath (Join-Path $scriptDirectory "$name.ps1") -Value @(
        'Write-Output ("ARGV=[" + ($args -join "|") + "]")'
        'exit 17'
      )
    }
    $script:previousLocalAppData = $env:LOCALAPPDATA
    $env:LOCALAPPDATA = $TestDrive
  }

  AfterAll {
    $env:LOCALAPPDATA = $script:previousLocalAppData
  }

  It 'leaves terminal titles to the calling host' {
    foreach ($launcher in Get-ChildItem (Join-Path $PSScriptRoot '../bin') -Filter '*.cmd') {
      [IO.File]::ReadAllText($launcher.FullName) | Should -Not -Match '(?im)^\s*@?title\s'
    }
    foreach ($scriptFile in Get-ChildItem (Join-Path $PSScriptRoot '../scripts') -Recurse -Filter '*.ps1') {
      [IO.File]::ReadAllText($scriptFile.FullName) | Should -Not -Match '(?i)(?:RawUI\.WindowTitle|\[Console\]::Title)\s*='
    }
  }

  It 'forwards arguments and preserves the child exit code for <Name>' -ForEach @(
    @{ Name = 'bootstrap'; Options = '-DryRun'; Expected = '-DryRun' }
    @{ Name = 'optimizer'; Options = 'Minimal -DryRun'; Expected = '-Profile|Minimal|-DryRun' }
    @{ Name = 'server-optimizer'; Options = '-WhatIf'; Expected = '-Profile|Server|-WhatIf' }
    @{ Name = 'ir'; Options = 'Full -OutputPath "report with spaces!" -ListOnly'; Expected = '-Profile|Full|-OutputPath|report with spaces!|-ListOnly' }
  ) {
    $launcher = Join-Path $launcherDirectory "$Name.cmd"
    $output = 'Y' | cmd.exe /d /c "call `"$launcher`" $Options" 2>&1
    $LASTEXITCODE | Should -Be 17 -Because ($output -join [Environment]::NewLine)
    ($output -join [Environment]::NewLine) | Should -Match ([regex]::Escape("ARGV=[$Expected]"))
  }
}
