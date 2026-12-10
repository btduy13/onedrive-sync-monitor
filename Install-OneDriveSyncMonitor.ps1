[CmdletBinding()]
param(
    [string]$WebhookUrl = '',
    [int]$IntervalSeconds = 60,
    [int]$StallMinutes = 15,
    [int]$ReminderMinutes = 60,
    [string]$ComputerName = '',
    [string]$Repository = 'btduy13/onedrive-sync-monitor',
    [switch]$DisableAutoUpdate,
    [switch]$EnableAutoUpdate,
    [switch]$PromptForWebhook,
    [switch]$SkipCloudRestart,
    [switch]$EnableMultiLibrary,
    # Set by the updater: a running forced sync defers the update, and the updater verifies the new monitor.
    [switch]$FromUpdater,
    [int]$SupervisorWaitSeconds = 180,
    [int]$VerifySeconds = 180,
    [string]$InstallPath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor')
)

$ErrorActionPreference = 'Stop'

function Test-WebhookAddress {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value) -or $Value -match '\s') { return $false }
    $parsed = $null
    return [Uri]::TryCreate($Value, [UriKind]::Absolute, [ref]$parsed) -and
        $parsed.Scheme -eq [Uri]::UriSchemeHttps -and
        -not [string]::IsNullOrWhiteSpace($parsed.Host) -and
        [string]::IsNullOrWhiteSpace($parsed.UserInfo)
}

function Convert-SecureInputToText {
    param([Security.SecureString]$Value)
    $pointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Value)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($pointer) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($pointer) }
}

$taskName = 'OneDrive Sync Monitor'
$sourceInstanceManager = Join-Path $PSScriptRoot 'Manage-OneDriveSyncMonitorInstances.ps1'
if (-not (Test-Path -LiteralPath $sourceInstanceManager -PathType Leaf)) { throw "Cannot find $sourceInstanceManager" }
. $sourceInstanceManager
$optionalFiles = @('Manage-OneDriveSyncMonitorUi.ps1', 'Setup-MultiLibrarySync.ps1', 'Setup-MultiLibrarySync.cmd')
$programFiles = @(Get-OneDriveMonitorProgramFiles | Where-Object { Test-Path -LiteralPath (Join-Path $PSScriptRoot $_) -PathType Leaf })
foreach ($name in Get-OneDriveMonitorProgramFiles) {
    if ($name -notin $programFiles -and $name -notin $optionalFiles) { throw "Missing payload: $name" }
}

# Re-running an installed copy would stop everything and then fail copying files onto themselves.
if ([IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\') -ieq [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')) {
    throw 'Run the installer from the extracted package, not from the installed folder.'
}
if (-not (Test-SafeMonitorInstallPath -InstallPath $InstallPath)) { throw 'Refusing to install outside the current-user LOCALAPPDATA folder.' }
$InstallPath = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
$monitorScript = Join-Path $InstallPath 'OneDriveSyncMonitor.ps1'
$configPath = Join-Path $InstallPath 'config.json'
$trayPath = Join-Path $InstallPath 'OneDriveSyncMonitorTray.exe'
$runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$version = [string](Get-Content -LiteralPath (Join-Path $PSScriptRoot 'version.json') -Raw | ConvertFrom-Json).version

# An update never stops a forced sync that is still running. A person running the installer by hand is not held back.
if ($FromUpdater) {
    # A record that exists but cannot be read on any try (being replaced, or torn) may be a running
    # forced sync, so the update waits for it as well.
    $forcedPath = Join-Path $InstallPath 'libraries\forced-sync.json'
    $forced = $null
    for ($try = 1; $try -le 5 -and $null -eq $forced -and (Test-Path -LiteralPath $forcedPath -PathType Leaf); $try++) {
        try { $forced = [IO.File]::ReadAllText($forcedPath, [Text.Encoding]::UTF8) | ConvertFrom-Json }
        catch { Start-Sleep -Milliseconds 200 }
    }
    if ($null -eq $forced -and (Test-Path -LiteralPath $forcedPath -PathType Leaf)) {
        throw [OperationCanceledException]::new('forced-sync.json cannot be read; the update waits until it can.')
    }
    $heartbeat = [DateTime]::MinValue
    if ($forced -and [string]$forced.Status -eq 'Running' -and
        [DateTime]::TryParse([string]$forced.HeartbeatUtc, [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::AdjustToUniversal -bor [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$heartbeat) -and
        ([DateTime]::UtcNow - $heartbeat).TotalMinutes -lt 5) {
        throw [OperationCanceledException]::new("A forced sync is running (heartbeat $($forced.HeartbeatUtc)); the update waits until it ends.")
    }
}

# Updaters before 1.8.0 do not pass -FromUpdater: they run the release from the install's staging folder.
$startedByUpdater = $FromUpdater -or (Test-OneDriveMonitorUpdateStage -PackageRoot $PSScriptRoot -InstallPath $InstallPath)

# One install, repair or rollback at a time for this user, until the rollback below is done. A second one
# changes nothing and says so; an updater records it as a deferred update.
$installLock = Enter-OneDriveMonitorInstallLock
if (-not $installLock) {
    throw [OperationCanceledException]::new('Another OneDrive Sync Monitor install, repair or rollback is running for this user. Nothing was changed; run setup again when it has finished.')
}
$backedUp = $false
try {
    # An update that stopped half way (crash, power loss) is undone before a new one starts. One that
    # got as far as starting its version is kept: that version is what this install updates from.
    $journal = Read-OneDriveMonitorJournal -InstallPath $InstallPath
    if ($journal -and $journal.Phase -ne 'Installed') {
        # Before the repair restarts the previous monitor: a version before 1.8.0 would start an update
        # again at once, beside this install. This install turns them back on when it succeeds.
        try { $null = Disable-OneDriveMonitorLegacyAutoUpdate -InstallPath $InstallPath -Version ([string]$journal.Version) -Reason "an interrupted update is repaired before $version installs" }
        catch { Write-Warning "Automatic updates could not be turned off: $($_.Exception.Message)" }
        $repairFailures = @(Undo-OneDriveMonitorUpdate -InstallPath $InstallPath -SupervisorWaitSeconds $SupervisorWaitSeconds)
        if ($repairFailures.Count) { throw ('An interrupted update could not be undone: ' + ($repairFailures -join '; ')) }
    }

    # The configuration, including any prompt, is settled before anything is stopped.
    $existing = $null
    if (Test-Path -LiteralPath $configPath) {
        try { $existing = Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json }
        catch { throw "Existing config cannot be read. Preserve it and investigate: $configPath" }
    }

    $protectedWebhook = if ($existing) { [string]$existing.WebhookUrlProtected } else { '' }
    if ($existing -and $null -ne $existing.Repository -and -not [string]::IsNullOrWhiteSpace([string]$existing.Repository)) {
        $Repository = [string]$existing.Repository
    }
    $autoUpdateEnabled = -not $DisableAutoUpdate
    $notifyItEmailEnabled = $true
    if ($existing -and $null -ne $existing.NotifyItEmailEnabled) {
        $notifyItEmailEnabled = [bool]$existing.NotifyItEmailEnabled
    }
    if ($existing -and $null -ne $existing.AutoUpdateEnabled) {
        $autoUpdateEnabled = [bool]$existing.AutoUpdateEnabled
    }
    # Turned off only because an earlier update failed and rolled back (AutoUpdateOffReason): this
    # install is the retry, so updates come back on. A failure turns them off again before the rollback.
    if ($existing -and -not [string]::IsNullOrWhiteSpace([string]$existing.AutoUpdateOffReason)) { $autoUpdateEnabled = $true }
    if ($DisableAutoUpdate) { $autoUpdateEnabled = $false }
    if ($EnableAutoUpdate) { $autoUpdateEnabled = $true }
    if ($PromptForWebhook) {
        while ($true) {
            $secureInput = Read-Host 'Paste the complete HTTPS Power Automate webhook URL on one line (blank keeps existing)' -AsSecureString
            if ($secureInput.Length -eq 0) {
                if (-not $protectedWebhook) { break }
                try {
                    $savedSecureInput = ConvertTo-SecureString -String $protectedWebhook -ErrorAction Stop
                    $savedPlainInput = Convert-SecureInputToText -Value $savedSecureInput
                    if (Test-WebhookAddress -Value $savedPlainInput) { break }
                }
                catch { }
                finally { $savedPlainInput = $null }
                Write-Warning 'The saved webhook URL is invalid. Enter a complete HTTPS URL to replace it.'
                continue
            }
            $plainInput = Convert-SecureInputToText -Value $secureInput
            try {
                if (Test-WebhookAddress -Value $plainInput) {
                    $protectedWebhook = $secureInput | ConvertFrom-SecureString
                    break
                }
            }
            finally { $plainInput = $null }
            Write-Warning 'Webhook URL is invalid. Copy the entire HTTPS URL from the Power Automate flow, with no quotes or spaces.'
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($WebhookUrl)) {
        if (-not (Test-WebhookAddress -Value $WebhookUrl)) { throw 'Webhook URL is invalid. Use the complete HTTPS URL from the Power Automate flow.' }
        $secureWebhook = ConvertTo-SecureString -String $WebhookUrl -AsPlainText -Force
        $protectedWebhook = $secureWebhook | ConvertFrom-SecureString
    }
    if ([string]::IsNullOrWhiteSpace($ComputerName)) {
        $ComputerName = if ($existing -and -not [string]::IsNullOrWhiteSpace([string]$existing.ComputerName)) { [string]$existing.ComputerName } else { $env:COMPUTERNAME }
    }

    # Keep every setting the user chose in the dashboard (sync threads, end-of-day hour, file
    # lists, stall restart, forced sync and update times, ...) and only refresh the values this installer manages.
    $newConfig = [ordered]@{}
    if ($existing) { foreach ($property in $existing.PSObject.Properties) { $newConfig[$property.Name] = $property.Value } }
    $newConfig.Remove('WebhookUrl')
    $newConfig.Remove('UpdateCheckHours')
    $newConfig.Remove('AutoUpdateOffReason')
    $newConfig['WebhookUrlProtected'] = $protectedWebhook
    $newConfig['ComputerName'] = $ComputerName
    $newConfig['DiagnosticsStaleMinutes'] = 30
    $newConfig['StallMinutes'] = $StallMinutes
    $newConfig['ReminderMinutes'] = $ReminderMinutes
    $newConfig['AutoUpdateEnabled'] = $autoUpdateEnabled
    $newConfig['NotifyItEmailEnabled'] = $notifyItEmailEnabled
    $newConfig['SafeRecoveryEnabled'] = if ($existing -and $null -ne $existing.SafeRecoveryEnabled) { [bool]$existing.SafeRecoveryEnabled } else { $true }
    $newConfig['Repository'] = $Repository

    New-Item -ItemType Directory -Path $InstallPath -Force | Out-Null
    $journal = Backup-OneDriveMonitorProgram -InstallPath $InstallPath
    $backedUp = $true
    $logPath = Join-Path $InstallPath 'monitor.log'
    $logOffset = if (Test-Path -LiteralPath $logPath -PathType Leaf) { (Get-Item -LiteralPath $logPath).Length } else { 0 }

    # What runs now is recorded before anything is stopped, so any failure here, or the next run after
    # a crash, puts back the previous program files, task, startup entries, stop files and processes.
    try {
        $instances = Get-OneDriveMonitorInstances -InstallPath $InstallPath
        $journal.Phase = 'Stopping'
        $journal.Instances = $instances
        Save-OneDriveMonitorJournal -InstallPath $InstallPath -Journal $journal
        Stop-OneDriveMonitorProcesses -InstallPath $InstallPath -SupervisorWaitSeconds $SupervisorWaitSeconds
        $journal.Phase = 'Copying'
        Save-OneDriveMonitorJournal -InstallPath $InstallPath -Journal $journal
        foreach ($name in $programFiles) {
            Copy-Item -LiteralPath (Join-Path $PSScriptRoot $name) -Destination (Join-Path $InstallPath $name) -Force
        }
        $configTemporary = $configPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
        try {
            $newConfig | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $configTemporary -Encoding UTF8
            # Replace swaps the file in one step; a reader never finds config.json missing or half written.
            if (Test-Path -LiteralPath $configPath) { [IO.File]::Replace($configTemporary, $configPath, [NullString]::Value) }
            else { [IO.File]::Move($configTemporary, $configPath) }
        } finally { Remove-Item -LiteralPath $configTemporary -Force -ErrorAction SilentlyContinue }

        # Sync comes back as it was: a pause stays paused, and sync that was on is on again before the
        # monitor starts, so its first check does not report a stopped supervisor.
        if ($null -eq $instances.SupervisorStop -and ($instances.Run.OneDriveMultiLibrarySync -or $EnableMultiLibrary)) {
            & (Join-Path $InstallPath 'MultiLibrarySync.ps1') -Enable
        }
        else {
            Set-OneDriveMonitorStopFile -Path (Join-Path $InstallPath 'libraries\supervisor.stop') -Content $instances.SupervisorStop
            if ($null -ne $instances.SupervisorStop) { Write-Host 'Sync stays paused as it was before; resume it from the dashboard.' }
        }
        # Company setup (-SkipCloudRestart) configures the single-library backup itself after this.
        if (-not $SkipCloudRestart) {
            if ($null -eq $instances.BackupStop -and $instances.Run.OneDriveCloudBackup -and (Test-Path -LiteralPath (Join-Path $InstallPath 'cloud-backup.json'))) {
                try { & (Join-Path $InstallPath 'OneDriveCloudBackup.ps1') -Enable }
                catch { Write-Warning "Previous cloud backup could not be restarted and remains OFF: $($_.Exception.Message)" }
            }
            else { Set-OneDriveMonitorStopFile -Path (Join-Path $InstallPath 'cloud-backup.stop') -Content $instances.BackupStop }
        }

        $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        if (-not (Test-Path -LiteralPath $powershell)) { throw "Windows PowerShell is missing: $powershell" }
        $arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -ConfigPath "{1}" -IntervalSeconds {2} -StallMinutes {3} -ReminderMinutes {4}' -f $monitorScript, $configPath, $IntervalSeconds, $StallMinutes, $ReminderMinutes
        $action = New-ScheduledTaskAction -Execute $powershell -Argument $arguments -WorkingDirectory $InstallPath
        $trigger = New-ScheduledTaskTrigger -AtLogOn
        $currentUser = [Security.Principal.WindowsIdentity]::GetCurrent().Name
        $principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)

        $startMethod = 'Task Scheduler'
        try {
            Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force -ErrorAction Stop | Out-Null
            # The task starts the monitor at logon now; a startup entry as well would start a second one.
            if ($instances.Run.OneDriveSyncMonitor) { Remove-ItemProperty -LiteralPath $runKey -Name 'OneDriveSyncMonitor' -ErrorAction Stop }
        }
        catch {
            Write-Warning "Task Scheduler unavailable ($($_.Exception.Message)). Using the current-user Startup registry entry."
            $startMethod = 'Current-user Startup'
            Set-ItemProperty -LiteralPath $runKey -Name 'OneDriveSyncMonitor' -Value ('"{0}" {1}' -f $powershell, $arguments) -ErrorAction Stop
        }
        Start-OneDriveMonitor -InstallPath $InstallPath
        Set-ItemProperty -LiteralPath $runKey -Name 'OneDriveSyncMonitorTray' -Value ('"{0}"' -f $trayPath) -ErrorAction Stop
        $journal.Phase = 'Installed'
        Save-OneDriveMonitorJournal -InstallPath $InstallPath -Journal $journal

        # Run by hand or by an updater older than 1.8.0, nobody else checks that the new monitor runs.
        if (-not $FromUpdater) {
            Write-Host "Waiting up to $VerifySeconds s for the new monitor to start..."
            if (-not (Wait-OneDriveMonitorStart -InstallPath $InstallPath -Version $version -LogOffset $logOffset -TimeoutSeconds $VerifySeconds)) {
                throw "The new monitor did not log its start (version=$version) within $VerifySeconds s."
            }
            Remove-OneDriveMonitorPrevious -InstallPath $InstallPath
        }
    }
    catch {
        $installError = $_
        $restoreFailures = @()
        # Before the old monitor comes back: a version before 1.8.0 would start this install again at once.
        $legacyUpdatesOff = $false
        try { $legacyUpdatesOff = Disable-OneDriveMonitorLegacyAutoUpdate -InstallPath $InstallPath -Version ([string]$journal.Version) -Reason ("the update to $version failed: " + $installError.Exception.Message) }
        catch { Write-Warning "Automatic updates could not be turned off: $($_.Exception.Message)" }
        try { $restoreFailures = @(Undo-OneDriveMonitorUpdate -InstallPath $InstallPath -SupervisorWaitSeconds $SupervisorWaitSeconds) }
        catch { $restoreFailures = @($_.Exception.Message) }
        $restoreText = if ($restoreFailures.Count) { 'restore incomplete: ' + ($restoreFailures -join '; ') } else { 'previous version, monitor and sync restored' }
        $logLine = '{0} ERROR installer: install failed: {1}; {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $installError.Exception.Message, $restoreText
        try { Add-Content -LiteralPath $logPath -Value $logLine -Encoding UTF8 } catch { }
        # Rolled back to a version before 1.8.0 by its own updater: that monitor sends no alert about it.
        if ($legacyUpdatesOff -and $startedByUpdater) {
            $outcome = if ($restoreFailures.Count) { $restoreText } else { 'rolled back to ' + [string]$journal.Version }
            $null = Send-OneDriveMonitorUpdateFailureAlert -InstallPath $InstallPath -PackageRoot $PSScriptRoot -TargetVersion $version -Outcome $outcome -Reason $installError.Exception.Message
        }
        Write-Warning "Install failed; $restoreText"
        throw $installError
    }
}
catch {
    # A failure before the backup changed nothing, so nothing is rolled back; but a monitor before 1.8.0
    # that started this update would start it again at every start.
    if (-not $backedUp -and $startedByUpdater -and $_.Exception -isnot [OperationCanceledException]) {
        Stop-OneDriveMonitorLegacyUpdateRetry -InstallPath $InstallPath -PackageRoot $PSScriptRoot -TargetVersion $version -Reason $_.Exception.Message
    }
    throw
}
finally { Exit-OneDriveMonitorInstallLock $installLock }
try {
    if (-not @(Get-OwnedTrayProcesses -InstallPath $InstallPath).Count) { Start-Process -FilePath $trayPath -WindowStyle Hidden -ErrorAction Stop | Out-Null }
}
catch { Write-Warning "Tray icon could not be started now ($($_.Exception.Message)); it will start at next logon." }

# Shortcuts to reopen the dashboard; if the tray is already running, it opens its window.
$shortcutPaths = @(
    (Join-Path ([Environment]::GetFolderPath('Desktop')) 'OneDrive Sync Monitor.lnk'),
    (Join-Path ([Environment]::GetFolderPath('Programs')) 'OneDrive Sync Monitor.lnk')
)
try {
    $shell = New-Object -ComObject WScript.Shell
    foreach ($shortcutPath in $shortcutPaths) {
        $shortcut = $shell.CreateShortcut($shortcutPath)
        $shortcut.TargetPath = $trayPath
        $shortcut.Arguments = '--dashboard'
        $shortcut.WorkingDirectory = $InstallPath
        $shortcut.IconLocation = $trayPath + ',0'
        $shortcut.Description = 'Open the OneDrive Sync Monitor dashboard'
        $shortcut.Save()
    }
    Write-Host "Shortcuts: Desktop and Start menu (OneDrive Sync Monitor)"
}
catch { Write-Warning "Shortcuts could not be created ($($_.Exception.Message)). Start $trayPath --dashboard instead." }

Write-Host "Installed: $taskName"
Write-Host "Startup method: $startMethod"
Write-Host "Install folder: $InstallPath"
Write-Host "Log: $(Join-Path $InstallPath 'monitor.log')"
Write-Host "State: $(Join-Path $InstallPath 'state.json')"
Write-Host "Tray icon: $trayPath"
if ([string]::IsNullOrWhiteSpace($protectedWebhook)) {
    Write-Host 'No webhook configured. Alerts will remain local until a Power Automate webhook URL is provided.' -ForegroundColor Yellow
}
else {
    Write-Host "Alert machine name: $ComputerName"
    Write-Host 'Run the test alert before relying on Teams/email delivery:'
    Write-Host "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$monitorScript`" -TestAlert"
}
