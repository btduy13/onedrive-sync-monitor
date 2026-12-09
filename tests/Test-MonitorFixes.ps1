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
        function Get-Process { [CmdletBinding()] param($Name) [pscustomobject]@{ Responding = $true; SessionId = [Diagnostics.Process]::GetCurrentProcess().SessionId } }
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

    # 7. OneDrive start and restart, on a fake clock and a fake process table. Only this session's
    #    OneDrive is watched, waited on and stopped; a start counts only when OneDrive is running
    #    afterwards; the copy the user runs is the one started; the state is saved on every path.
    $localExe = Join-Path $testRoot 'local\Microsoft\OneDrive\OneDrive.exe'
    $machineExe = Join-Path $testRoot 'pf\Microsoft OneDrive\OneDrive.exe'
    foreach ($exe in @($localExe, $machineExe)) {
        New-Item -ItemType Directory -Path (Split-Path -Parent $exe) -Force | Out-Null
        Set-Content -LiteralPath $exe -Value 'stub' -Encoding ASCII
    }
    $savedLocal = $env:LOCALAPPDATA; $savedPf = $env:ProgramFiles; $savedPf86 = ${env:ProgramFiles(x86)}
    $env:LOCALAPPDATA = Join-Path $testRoot 'local'; $env:ProgramFiles = Join-Path $testRoot 'pf'; ${env:ProgramFiles(x86)} = Join-Path $testRoot 'pf86'
    try { & {
        $sid = [Diagnostics.Process]::GetCurrentProcess().SessionId
        $dataDir = Join-Path $testRoot 'data'
        $stallPath = Join-Path $dataDir 'stall-recovery.json'
        $recoveryPath = Join-Path $dataDir 'recovery-state.json'
        $logPath = Join-Path $dataDir 'monitor.log'
        $config = [pscustomobject]@{ StallRestartEnabled = $true; StallRestartMinutes = 30; SafeRecoveryEnabled = $true }
        $stallResult = [pscustomobject]@{ Issues = @([pscustomobject]@{ Code = 'Sync.Stall' }) }
        $stoppedResult = [pscustomobject]@{ Issues = @([pscustomobject]@{ Code = 'Process.Stopped' }) }

        function Get-Process { [CmdletBinding()] param($Name) @($script:procs | Where-Object { $script:clock -lt $_.ExitAt }) }
        function Start-Sleep { param($Seconds) $script:clock += $Seconds }
        function Stop-Process { [CmdletBinding()] param($Id, [switch]$Force)
            $script:killed += $Id
            foreach ($p in @($script:procs | Where-Object { $_.Id -eq $Id })) { $p.ExitAt = $script:clock } }
        function Get-AuthenticodeSignature { [CmdletBinding()] param($LiteralPath)
            [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, C=US' } } }
        function Start-Process { [CmdletBinding()] param($FilePath, $ArgumentList, $WindowStyle, [switch]$PassThru)
            $script:starts += [pscustomobject]@{ Path = $FilePath; Argument = $ArgumentList; At = $script:clock }
            if ($ArgumentList -eq '/shutdown') {
                # Each running OneDrive of this session exits ShutdownSeconds after /shutdown.
                foreach ($p in @($script:procs | Where-Object { $_.SessionId -eq $sid -and $script:clock -lt $_.ExitAt })) { $p.ExitAt = $script:clock + $p.ShutdownSeconds }
                $launcher = [pscustomobject]@{}
                $launcher | Add-Member -MemberType ScriptMethod -Name WaitForExit -Value { param($Milliseconds) $true }
                return $launcher
            }
            & $script:onStart $FilePath
        }
        function Add-FakeOneDrive { param($SessionId, $Path, $ShutdownSeconds = 5, $Lifetime = [double]::MaxValue)
            $script:nextId++
            $script:procs += [pscustomobject]@{ Id = $script:nextId; SessionId = $SessionId; Path = $Path; Responding = $true
                ShutdownSeconds = $ShutdownSeconds; ExitAt = $script:clock + $Lifetime } }
        function Reset-Fake {
            $script:clock = 0; $script:nextId = 0; $script:procs = @(); $script:starts = @(); $script:killed = @()
            $script:onStart = { param($Path) Add-FakeOneDrive -SessionId $sid -Path $Path }
            foreach ($file in @($stallPath, $recoveryPath, $logPath, $StatePath)) { Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue }
            # OneDrive has reported a stall for an hour, past StallRestartMinutes.
            @{ StallSinceUtc = [DateTime]::UtcNow.AddMinutes(-60).ToString('o'); LastRestartUtc = ''; LastDecision = 'Waiting' } | ConvertTo-Json | Set-Content -LiteralPath $stallPath
        }
        function Get-Starts { @($script:starts | Where-Object { $_.Argument -eq '/background' }) }
        function Read-Json($Path) { Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json }

        # a. The old instance exits slowly (90 s), or ignores /shutdown and is stopped after 120 s.
        #    Either way OneDrive is started only after it has gone, and another user's OneDrive is left alone.
        foreach ($shutdownSeconds in @(90, 600)) {
            Reset-Fake
            Add-FakeOneDrive -SessionId $sid -Path $localExe -ShutdownSeconds $shutdownSeconds
            Add-FakeOneDrive -SessionId ($sid + 1) -Path $machineExe -ShutdownSeconds 600
            Invoke-OneDriveStallRecovery -Result $stallResult -Config $config
            $old = $script:procs[0]; $starts = @(Get-Starts)
            $expectedKilled = if ($shutdownSeconds -eq 600) { '1' } else { '' }
            Assert (($script:killed -join ',') -eq $expectedKilled) "slow exit ${shutdownSeconds}s: stopped '$($script:killed -join ',')', expected '$expectedKilled'."
            Assert ($old.ExitAt -ge 90) "slow exit ${shutdownSeconds}s: old OneDrive gone at $($old.ExitAt) s, before the graceful wait."
            Assert ($starts.Count -eq 1 -and $starts[0].Path -eq $localExe -and $starts[0].At -ge $old.ExitAt) "slow exit ${shutdownSeconds}s: start at $($starts[0].At) s, old exit at $($old.ExitAt) s, starts=$($starts.Count)."
            $record = Read-Json $stallPath
            Assert ($record.LastDecision -eq 'Restart' -and $record.LastRestartUtc -and -not $record.StallSinceUtc) "slow exit ${shutdownSeconds}s: state $($record | ConvertTo-Json -Compress)."
        }

        # b. The new OneDrive never appears, or hands off and quits within seconds: start twice, log ERROR,
        #    no 2 hour cooldown. Safe recovery then retries after 5 minutes instead of 30.
        foreach ($onStart in @({ param($Path) }, { param($Path) Add-FakeOneDrive -SessionId $sid -Path $Path -Lifetime 3 })) {
            Reset-Fake
            Add-FakeOneDrive -SessionId $sid -Path $localExe
            $script:onStart = $onStart
            Invoke-OneDriveStallRecovery -Result $stallResult -Config $config
            $record = Read-Json $stallPath
            Assert (@(Get-Starts).Count -eq 2) "no new OneDrive: started $(@(Get-Starts).Count) times, expected 2."
            Assert ($record.LastDecision -eq 'RestartFailed' -and -not $record.LastRestartUtc -and -not $record.StallSinceUtc) "no new OneDrive: state $($record | ConvertTo-Json -Compress)."
            Assert ((Get-Content -LiteralPath $logPath -Raw) -match 'ERROR RECOVERY OneDrive restart failed') 'no new OneDrive: restart failure not logged as ERROR.'

            Invoke-SafeOneDriveRecovery -Result $stoppedResult -Config $config
            Assert (@(Get-Starts).Count -eq 3 -and (Read-Json $recoveryPath).Verified -eq $false) 'safe recovery: failed start not recorded as unverified.'
            Assert ((Get-Content -LiteralPath $logPath -Raw) -match 'ERROR RECOVERY OneDrive is not running after a start') 'safe recovery: failed start not logged as ERROR.'
            Invoke-SafeOneDriveRecovery -Result $stoppedResult -Config $config
            Assert (@(Get-Starts).Count -eq 3) 'safe recovery: retried within 5 minutes.'
            foreach ($verified in @($false, $true)) {
                $prior = Read-Json $recoveryPath
                $prior.LastAttemptUtc = [DateTime]::UtcNow.AddMinutes(-6).ToString('o'); $prior.Verified = $verified
                $prior | ConvertTo-Json | Set-Content -LiteralPath $recoveryPath
                $before = @(Get-Starts).Count
                Invoke-SafeOneDriveRecovery -Result $stoppedResult -Config $config
                $expected = if ($verified) { $before } else { $before + 1 }
                Assert (@(Get-Starts).Count -eq $expected) "safe recovery 6 min after a start (verified=$verified): $(@(Get-Starts).Count) starts, expected $expected."
            }
        }

        # c. Both installs present, the Program Files copy running: the restart uses that copy.
        Reset-Fake
        Add-FakeOneDrive -SessionId $sid -Path $machineExe
        Invoke-OneDriveStallRecovery -Result $stallResult -Config $config
        Assert ($script:starts.Count -eq 2 -and @($script:starts | Where-Object { $_.Path -ne $machineExe }).Count -eq 0) ('two installs: used ' + (@($script:starts | ForEach-Object { "$($_.Argument)=$($_.Path)" }) -join ', '))

        # d. The check remembers the running copy and ignores another user's OneDrive: once this user's
        #    OneDrive stops, Process.Stopped is raised and safe recovery starts the remembered copy.
        function Get-MonitorConfig { [pscustomobject]@{ DiagnosticsStaleMinutes = 30; StallMinutes = 15; ReminderMinutes = 60; ComputerName = 'TEST'; WebhookUrl = ''; NotifyItEmailEnabled = $false } }
        function Send-WebhookAlert { $true }
        function Get-OneDriveAccounts { @() }
        function Get-ItemProperty { [CmdletBinding()] param($Path, $Name) }
        Reset-Fake
        Add-FakeOneDrive -SessionId $sid -Path $machineExe
        Add-FakeOneDrive -SessionId ($sid + 1) -Path $localExe
        $check = @(Invoke-OneDriveCheck 6>$null | Where-Object { $_.PSObject.Properties['Issues'] })[-1]
        Assert (-not (@($check.Issues.Code) -contains 'Process.Stopped')) 'check: running OneDrive reported as stopped.'
        $script:procs[0].ExitAt = $script:clock
        $check = @(Invoke-OneDriveCheck 6>$null | Where-Object { $_.PSObject.Properties['Issues'] })[-1]
        Assert (@($check.Issues.Code) -contains 'Process.Stopped') "check: another session's OneDrive hid this user's stopped OneDrive."
        Invoke-SafeOneDriveRecovery -Result $check -Config $config
        $starts = @(Get-Starts)
        Assert ($starts.Count -eq 1 -and $starts[0].Path -eq $machineExe) ('safe recovery started ' + (@($starts | ForEach-Object { $_.Path }) -join ', ') + ", expected $machineExe.")
        Assert ($script:killed.Count -eq 0 -and (Read-Json $recoveryPath).Verified -eq $true) 'safe recovery: stopped a process or did not verify the start.'

        # e. Start-Process throws: no exception escapes and the stall state is still saved.
        Reset-Fake
        Add-FakeOneDrive -SessionId $sid -Path $localExe
        $script:onStart = { param($Path) throw 'start refused' }
        Invoke-OneDriveStallRecovery -Result $stallResult -Config $config
        $record = Read-Json $stallPath
        Assert ($record.LastDecision -eq 'RestartFailed' -and -not $record.StallSinceUtc -and -not $record.LastRestartUtc) "throwing start: state $($record | ConvertTo-Json -Compress)."
        Assert ((Get-Content -LiteralPath $logPath -Raw) -match 'ERROR RECOVERY OneDrive restart failed .*start refused') 'throwing start: not logged as ERROR.'
        Invoke-SafeOneDriveRecovery -Result $stoppedResult -Config $config
        Assert ((Read-Json $recoveryPath).Verified -eq $false) 'throwing start: safe recovery did not record an unverified start.'
    } }
    finally { $env:LOCALAPPDATA = $savedLocal; $env:ProgramFiles = $savedPf; ${env:ProgramFiles(x86)} = $savedPf86 }
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Variable -Name OdsmTestRestored, OdsmTestTrayWait -Scope Global -ErrorAction SilentlyContinue
}
'PASS: 7 monitor alert, encoding, install-restore and OneDrive restart scenarios (no live data changed).'
