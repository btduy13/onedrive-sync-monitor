param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# Everything runs under a temp folder; no task, startup entry, webhook or real install is touched.
$testRoot = Join-Path $env:TEMP ('OdsmMonitorFixes-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path (Join-Path $testRoot 'data\libraries') -Force | Out-Null
$utf8NoBom = New-Object Text.UTF8Encoding($false)
# Non-ASCII names built from code points so this file stays ASCII for PowerShell 5.1.
$dashName = 'Projects ' + [char]0x2013 + ' Design'
$vietnamese = [string][char]0x0110 + [char]0x1ED3 + 'ng b' + [char]0x1ED9

. (Join-Path $SourceRoot 'OneDriveSyncMonitor.ps1') -LoadFunctionsOnly `
    -ConfigPath (Join-Path $testRoot 'data\config.json') -LogPath (Join-Path $testRoot 'data\monitor.log') `
    -StatePath (Join-Path $testRoot 'data\state.json') -CloudStatePath (Join-Path $testRoot 'data\cloud-backup-state.json')
$statusPath = Join-Path $testRoot 'data\libraries\status.json'

try {
    # 1. Supervisor JSON (UTF-8 without BOM) keeps non-ASCII names.
    & {
        [IO.File]::WriteAllText($statusPath, (@{ Libraries = @(@{ Name = $dashName }) } | ConvertTo-Json -Depth 4), $utf8NoBom)
        $read = Read-MonitorJsonFile -Path $statusPath
        Assert ($read.Libraries[0].Name -ceq $dashName) "UTF-8 name decoded as '$($read.Libraries[0].Name)'."
    }

    # 2. A file briefly locked by File.Replace is retried; a lasting lock still fails after 3 tries.
    & {
        $script:lock = [IO.File]::Open($statusPath, 'Open', 'ReadWrite', 'None')
        $script:sleeps = 0
        function Start-Sleep { $script:sleeps++; if ($script:lock) { $script:lock.Dispose(); $script:lock = $null } }
        $read = Read-MonitorJsonFile -Path $statusPath
        Assert ($script:sleeps -eq 1 -and $read.Libraries[0].Name -ceq $dashName) 'Transient lock was not retried.'

        $script:lock = [IO.File]::Open($statusPath, 'Open', 'ReadWrite', 'None')
        $script:sleeps = 0
        function Start-Sleep { $script:sleeps++ }
        $failed = $false
        try { Read-MonitorJsonFile -Path $statusPath | Out-Null } catch { $failed = $true }
        finally { $script:lock.Dispose(); $script:lock = $null }
        Assert ($failed -and $script:sleeps -eq 2) "Lasting lock: failed=$failed after $($script:sleeps) waits."
    }

    # 3. Normal supervisor work states raise no alert; a real problem does, with the name intact.
    & {
        $libraries = @('Monitoring', 'Scanning', 'InProgress', 'Pending', 'Retrying', 'WriteVerified', 'Blocked') |
            ForEach-Object { @{ Name = $(if ($_ -eq 'Blocked') { $dashName } else { "Lib $_" }); Status = $_ } }
        $status = @{ CheckedUtc = [DateTime]::UtcNow.ToString('o'); Libraries = $libraries } | ConvertTo-Json -Depth 4
        [IO.File]::WriteAllText($statusPath, $status, $utf8NoBom)

        function Get-MonitorConfig { [pscustomobject]@{ DiagnosticsStaleMinutes = 30; StallMinutes = 15; ReminderMinutes = 60; ComputerName = 'TEST'; WebhookUrl = ''; NotifyItEmailEnabled = $false } }
        function Read-MonitorState { $null }
        function Write-MonitorState { }
        function Send-WebhookAlert { $true }
        function Invoke-SafeOneDriveRecovery { }
        function Get-OneDriveAccounts { @() }
        function Get-Process { [CmdletBinding()] param($Name) [pscustomobject]@{ Responding = $true } }
        function Get-ItemProperty { [CmdletBinding()] param($Path, $Name)
            if ($Name -eq 'OneDriveMultiLibrarySync') { [pscustomobject]@{ OneDriveMultiLibrarySync = 'enabled' } } }
        # Status file locked on the first read, as during the supervisor's File.Replace.
        $script:lock = [IO.File]::Open($statusPath, 'Open', 'ReadWrite', 'None')
        function Start-Sleep { if ($script:lock) { $script:lock.Dispose(); $script:lock = $null } }

        $check = @(Invoke-OneDriveCheck 6>$null | Where-Object { $_.PSObject.Properties['Issues'] })[-1]
        $libraryIssues = @($check.Issues | Where-Object { $_.Code -like 'Library.*' })
        Assert ($libraryIssues.Count -eq 1) ('Expected only the blocked library, got: ' + (@($libraryIssues | ForEach-Object { "$($_.Code)/$($_.Account)" }) -join ', '))
        Assert ($libraryIssues[0].Code -eq 'Library.Blocked' -and $libraryIssues[0].Account -ceq $dashName) "Blocked library reported as $($libraryIssues[0].Code)/$($libraryIssues[0].Account)."
    }

    # 4. Webhook body is sent as UTF-8 bytes, so IT email keeps non-ASCII text.
    & {
        function Invoke-RestMethod { param($Uri, $Method, $ContentType, $Body, $TimeoutSec) $script:sent = @{ ContentType = $ContentType; Body = $Body } }
        $result = [pscustomobject]@{ Status = 'Test'; TimestampUtc = [DateTime]::UtcNow.ToString('o'); TimestampLocal = 'now'; Computer = 'TEST'
            Text = $vietnamese; Issues = @(); Accounts = @() }
        Assert (Send-WebhookAlert -Url 'https://example.invalid/hook' -Result $result -Reason 'test' -SendItEmail $false) 'Webhook send reported failure.'
        Assert ($script:sent.ContentType -match 'charset=utf-8') "Content type was '$($script:sent.ContentType)'."
        Assert ($script:sent.Body -is [byte[]]) 'Body was not sent as bytes.'
        $decoded = [Text.Encoding]::UTF8.GetString($script:sent.Body) | ConvertFrom-Json
        Assert ($decoded.text -ceq $vietnamese) "Webhook text arrived as '$($decoded.text)'."
    }

    # 5. Restore brings back the task, tray, startup entries and multi-library sync after a failed install.
    $install = Join-Path $testRoot 'restore'
    New-Item -ItemType Directory -Path $install -Force | Out-Null
    Set-Content -LiteralPath (Join-Path $install 'MultiLibrarySync.ps1') -Value 'param([switch]$Enable) if ($Enable) { Set-Content -LiteralPath (Join-Path $PSScriptRoot "enabled.txt") -Value 1 }' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $install 'OneDriveSyncMonitorTray.exe') -Value 'stub' -Encoding ASCII
    & {
        . (Join-Path $SourceRoot 'Manage-OneDriveSyncMonitorInstances.ps1')
        $script:calls = @()
        function Set-ItemProperty { [CmdletBinding()] param($LiteralPath, $Name, $Value) $script:calls += "run:$Name=$Value" }
        function Get-ScheduledTask { [CmdletBinding()] param($TaskName) $null }
        function Register-ScheduledTask { [CmdletBinding()] param($TaskName, $TaskPath, $InputObject) $script:calls += "register:$TaskName" }
        function Start-ScheduledTask { [CmdletBinding()] param($TaskName) $script:calls += "start:$TaskName" }
        function Get-Process { [CmdletBinding()] param($Name) }
        function Start-Process { [CmdletBinding()] param($FilePath, $WindowStyle) $script:calls += "process:$(Split-Path -Leaf $FilePath)" }
        $previous = [pscustomobject]@{
            MultiWasEnabled = $true; BackupWasEnabled = $false; TrayWasRunning = $true
            PreviousTask = [pscustomobject]@{ TaskName = 'OneDrive Sync Monitor'; TaskPath = '\' }
            RemovedStartup = [ordered]@{ OneDriveMultiLibrarySync = 'multi'; OneDriveSyncMonitorTray = 'tray' }
        }
        $failures = @(Restore-OneDriveMonitorInstances -InstallPath $install -Previous $previous)
        Assert ($failures.Count -eq 0) ('Restore reported: ' + ($failures -join '; '))
        Assert (Test-Path -LiteralPath (Join-Path $install 'enabled.txt')) 'MultiLibrarySync.ps1 -Enable was not run.'
        foreach ($expected in @('run:OneDriveSyncMonitorTray=tray', 'register:OneDrive Sync Monitor', 'start:OneDrive Sync Monitor', 'process:OneDriveSyncMonitorTray.exe')) {
            Assert ($script:calls -contains $expected) "Restore did not do '$expected'. Calls: $($script:calls -join ', ')"
        }

        Remove-Item -LiteralPath (Join-Path $install 'enabled.txt')
        Restore-OneDriveMonitorInstances -InstallPath $install -Previous $previous -SkipCloudRestart | Out-Null
        Assert (-not (Test-Path -LiteralPath (Join-Path $install 'enabled.txt'))) '-SkipCloudRestart still restarted sync.'
    }

    # 6. Installer: a failure after the stop (locked tray exe, then a failing -Enable) restores and rethrows.
    $package = Join-Path $testRoot 'package'
    $target = Join-Path $testRoot 'installed'
    New-Item -ItemType Directory -Path $package, $target -Force | Out-Null
    Copy-Item -LiteralPath (Join-Path $SourceRoot 'Install-OneDriveSyncMonitor.ps1') -Destination $package
    foreach ($name in @('OneDriveSyncMonitor.ps1', 'Update-OneDriveSyncMonitor.ps1', 'OneDriveCloudBackup.ps1', 'New-CloudBackupCertificate.ps1',
            'Find-CompanyBackupSource.ps1', 'Uninstall-OneDriveSyncMonitor.ps1', 'OneClick-Uninstall.cmd', 'OneClick-Setup.ps1',
            'OneClick-Setup.cmd', 'OneDriveSyncMonitorTray.exe')) {
        Set-Content -LiteralPath (Join-Path $package $name) -Value 'stub' -Encoding ASCII
    }
    Set-Content -LiteralPath (Join-Path $package 'version.json') -Value '{"version":"0.0.0"}' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $package 'MultiLibrarySync.ps1') -Value 'param([switch]$Enable) throw "stub enable failed"' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $package 'Manage-OneDriveSyncMonitorInstances.ps1') -Encoding ASCII -Value @'
function Stop-OneDriveMonitorInstances { param($InstallPath) [pscustomobject]@{ MultiWasEnabled = $true; BackupWasEnabled = $false } }
function Restore-OneDriveMonitorInstances { param($InstallPath, $Previous, [switch]$SkipCloudRestart)
    $global:OdsmTestRestored += @("$InstallPath|$($Previous.MultiWasEnabled)"); @() }
'@
    & {
        # Guards: any real scheduling or startup change fails the test instead of happening.
        function Register-ScheduledTask { throw 'real task registration attempted' }
        function Set-ItemProperty { throw 'real startup entry change attempted' }
        function Start-Process { throw 'real process start attempted' }
        function Stop-Process { }
        function Get-Process { [CmdletBinding()] param($Name)
            if ($Name -eq 'OneDriveSyncMonitorTray') { [pscustomobject]@{ Id = 0; Path = (Join-Path $target 'OneDriveSyncMonitorTray.exe') } } }
        function Wait-Process { [CmdletBinding()] param($InputObject, $Timeout) $global:OdsmTestTrayWait = $Timeout }

        foreach ($case in @('LockedTray', 'EnableFails')) {
            $global:OdsmTestRestored = @()
            $global:OdsmTestTrayWait = $null
            $lock = $null
            if ($case -eq 'LockedTray') {
                Set-Content -LiteralPath (Join-Path $target 'OneDriveSyncMonitorTray.exe') -Value 'old' -Encoding ASCII
                $lock = [IO.File]::Open((Join-Path $target 'OneDriveSyncMonitorTray.exe'), 'Open', 'ReadWrite', 'None')
            }
            $installError = $null
            try { & (Join-Path $package 'Install-OneDriveSyncMonitor.ps1') -InstallPath $target 3>$null 6>$null | Out-Null }
            catch { $installError = $_ }
            finally { if ($lock) { $lock.Dispose() } }
            Assert ($null -ne $installError) "${case}: installer did not rethrow."
            Assert ($global:OdsmTestRestored.Count -eq 1 -and $global:OdsmTestRestored[0] -eq "$target|True") "${case}: restore not run once with previous state ($($global:OdsmTestRestored -join ', '))."
            Assert ($global:OdsmTestTrayWait -eq 10) "${case}: installer did not wait for the old tray to exit."
            Assert ((Get-Content -LiteralPath (Join-Path $target 'monitor.log') -Raw) -match 'install failed') "${case}: failure not logged."
            if ($case -eq 'EnableFails') { Assert ($installError.Exception.Message -match 'stub enable failed') "${case}: wrong error rethrown: $($installError.Exception.Message)" }
            Remove-Item -LiteralPath (Join-Path $target 'monitor.log') -Force
        }
    }
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name OdsmTestRestored, OdsmTestTrayWait -Scope Global -ErrorAction SilentlyContinue
}
'PASS: 6 monitor alert, encoding and install-restore scenarios (no live data changed).'
