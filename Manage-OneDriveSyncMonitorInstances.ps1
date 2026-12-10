# Shared, current-user instance handling for install, update and uninstall. Dot-source only.
#
# An update records the previous program files and what was running in <install>\.previous\journal.json,
# so this version or the next one can undo a failed or interrupted update. Keep this shape stable:
#   Phase      Backed | Stopping | Copying | Installed | RollingBack
#   Version    version.json of the backed-up files
#   Files      { <program file>: <SHA-256>, or null when the file did not exist }
#   Instances  what ran before the update (Get-OneDriveMonitorInstances), from Stopping on

function Get-OneDriveMonitorProgramFiles {
    # Everything the installer copies, in copy order. This helper goes first, so an installed updater
    # never finds an older helper beside it. version.json goes last, so a crash mid-copy still reports
    # the old version and the monitor asks for the update again, whose installer undoes the copy first.
    @('Manage-OneDriveSyncMonitorInstances.ps1', 'OneDriveSyncMonitor.ps1', 'Update-OneDriveSyncMonitor.ps1',
        'Install-OneDriveSyncMonitor.ps1', 'Uninstall-OneDriveSyncMonitor.ps1', 'OneDriveCloudBackup.ps1',
        'MultiLibrarySync.ps1', 'Find-CompanyBackupSource.ps1', 'Manage-OneDriveSyncMonitorUi.ps1',
        'New-CloudBackupCertificate.ps1', 'Setup-MultiLibrarySync.ps1', 'Setup-MultiLibrarySync.cmd',
        'OneClick-Setup.ps1', 'OneClick-Setup.cmd', 'OneClick-Uninstall.cmd', 'OneDriveSyncMonitorTray.exe',
        'version.json')
}

function Test-SafeMonitorInstallPath {
    param([string]$InstallPath)
    if ([string]::IsNullOrWhiteSpace($InstallPath) -or -not [IO.Path]::IsPathRooted($InstallPath)) { return $false }
    try {
        $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
        $local = [IO.Path]::GetFullPath($env:LOCALAPPDATA).TrimEnd('\')
        return $root.StartsWith($local + '\', [StringComparison]::OrdinalIgnoreCase) -and
            -not ($root -match '^[A-Za-z]:$')
    }
    catch { return $false }
}

function Test-MonitorScriptCommand {
    param([string]$CommandLine, [string]$ScriptPath)
    if ([string]::IsNullOrWhiteSpace($CommandLine)) { return $false }
    $match = [regex]::Match($CommandLine, '(?i)(?:^|\s)-File\s+(?:"([^"]+)"|(\S+))')
    if (-not $match.Success) { return $false }
    if ($CommandLine.Substring(0, $match.Index) -match '(?i)(?:^|\s)-(?:Command|EncodedCommand|C|Enc)(?:\s|$)') { return $false }
    $found = if ($match.Groups[1].Success) { $match.Groups[1].Value } else { $match.Groups[2].Value }
    try {
        return [IO.Path]::GetFullPath($found).TrimEnd('\') -ieq [IO.Path]::GetFullPath($ScriptPath).TrimEnd('\')
    }
    catch { return $false }
}

function Test-MonitorProcessIdentity {
    param([string]$CommandLine, [string]$MonitorPath, [string]$BackupPath)
    return (Test-MonitorScriptCommand -CommandLine $CommandLine -ScriptPath $MonitorPath) -or
        (Test-MonitorScriptCommand -CommandLine $CommandLine -ScriptPath $BackupPath) -or
        (Test-MonitorScriptCommand -CommandLine $CommandLine -ScriptPath (Join-Path (Split-Path $MonitorPath -Parent) 'MultiLibrarySync.ps1'))
}

function Test-MonitorProcessStillRunning {
    param([int]$ProcessId, [string]$MonitorPath, [string]$BackupPath)
    $candidate = Get-CimInstance Win32_Process -Filter ("ProcessId = {0}" -f $ProcessId) -ErrorAction SilentlyContinue
    if (-not $candidate) { return $false }
    return Test-MonitorProcessIdentity -CommandLine ([string]$candidate.CommandLine) -MonitorPath $MonitorPath -BackupPath $BackupPath
}

function Test-MonitorStartupCommand {
    param([string]$CommandLine, [string]$TargetPath)
    if ([string]::IsNullOrWhiteSpace($CommandLine)) { return $false }
    $match = [regex]::Match($CommandLine.Trim(), '^(?:"([^"]+)"|(\S+))$')
    if (-not $match.Success) { return $false }
    $found = if ($match.Groups[1].Success) { $match.Groups[1].Value } else { $match.Groups[2].Value }
    try { return [IO.Path]::GetFullPath($found).TrimEnd('\') -ieq [IO.Path]::GetFullPath($TargetPath).TrimEnd('\') }
    catch { return $false }
}

function Get-OwnedScriptProcesses {
    param([Parameter(Mandatory = $true)][string[]]$ScriptPath)
    @(Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe' OR Name = 'pwsh.exe'" -ErrorAction Stop | Where-Object {
        $commandLine = [string]$_.CommandLine
        @($ScriptPath | Where-Object { Test-MonitorScriptCommand -CommandLine $commandLine -ScriptPath $_ }).Count -gt 0
    })
}

function Get-OwnedTrayProcesses {
    param([Parameter(Mandatory = $true)][string]$InstallPath)
    $tray = Join-Path $InstallPath 'OneDriveSyncMonitorTray.exe'
    @(Get-Process -Name 'OneDriveSyncMonitorTray' -ErrorAction SilentlyContinue | Where-Object {
        try { [IO.Path]::GetFullPath($_.Path) -ieq $tray } catch { $false }
    })
}

function Get-OwnedMonitorTask {
    param([Parameter(Mandatory = $true)][string]$InstallPath)
    $taskName = 'OneDrive Sync Monitor'
    $task = Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    if (-not $task) { return $null }
    $currentUser = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    $taskUser = [string]$task.Principal.UserId
    $taskOwned = $false
    if ($taskUser) {
        try {
            $taskSid = if ($taskUser -match '^S-1-') { $taskUser } else {
                ([Security.Principal.NTAccount]::new($taskUser)).Translate([Security.Principal.SecurityIdentifier]).Value
            }
            $taskOwned = $taskSid -eq [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        } catch { $taskOwned = $false }
    }
    if (-not $taskOwned) { throw "Task '$taskName' belongs to '$taskUser', not '$currentUser'; refusing to change it." }
    $monitor = Join-Path $InstallPath 'OneDriveSyncMonitor.ps1'
    if (-not @($task.Actions | Where-Object { Test-MonitorScriptCommand -CommandLine ([string]$_.Arguments) -ScriptPath $monitor }).Count) {
        throw "Task '$taskName' points elsewhere; refusing to change it."
    }
    return $task
}

function Read-OneDriveMonitorStopFile {
    param([Parameter(Mandatory = $true)][string]$Path)
    if (Test-Path -LiteralPath $Path -PathType Leaf) { return [IO.File]::ReadAllText($Path) }
    return $null
}

function Set-OneDriveMonitorStopFile {
    # $Content $null removes the file. Untyped on purpose: [string] would turn $null into ''.
    param([Parameter(Mandatory = $true)][string]$Path, $Content)
    if ($null -eq $Content) {
        if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    }
    else { [IO.File]::WriteAllText($Path, [string]$Content) }
}

function Get-OneDriveMonitorInstances {
    # What this install runs now. Throws, before anything changes, if the task or a startup entry
    # belongs to another user or install.
    param([Parameter(Mandatory = $true)][string]$InstallPath)
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $task = Get-OwnedMonitorTask -InstallPath $root
    $values = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue
    $run = [ordered]@{}
    foreach ($entry in @(
        @{ Name = 'OneDriveSyncMonitor'; Path = (Join-Path $root 'OneDriveSyncMonitor.ps1'); IsScript = $true },
        @{ Name = 'OneDriveCloudBackup'; Path = (Join-Path $root 'OneDriveCloudBackup.ps1'); IsScript = $true },
        @{ Name = 'OneDriveMultiLibrarySync'; Path = (Join-Path $root 'MultiLibrarySync.ps1'); IsScript = $true },
        @{ Name = 'OneDriveSyncMonitorTray'; Path = (Join-Path $root 'OneDriveSyncMonitorTray.exe'); IsScript = $false }
    )) {
        $value = [string]$values.($entry.Name)
        $run[$entry.Name] = $null
        if (-not $value) { continue }
        $owned = if ($entry.IsScript) { Test-MonitorScriptCommand -CommandLine $value -ScriptPath $entry.Path }
            else { Test-MonitorStartupCommand -CommandLine $value -TargetPath $entry.Path }
        if (-not $owned) { throw "Startup entry '$($entry.Name)' points elsewhere; refusing to change it." }
        $run[$entry.Name] = $value
    }
    [pscustomobject]@{
        TaskName = 'OneDrive Sync Monitor'
        TaskPath = if ($task) { [string]$task.TaskPath } else { '\' }
        TaskXml = if ($task) { [string](Export-ScheduledTask -TaskName $task.TaskName -TaskPath $task.TaskPath) } else { $null }
        Run = [pscustomobject]$run
        SupervisorStop = Read-OneDriveMonitorStopFile -Path (Join-Path $root 'libraries\supervisor.stop')
        BackupStop = Read-OneDriveMonitorStopFile -Path (Join-Path $root 'cloud-backup.stop')
        TrayRunning = @(Get-OwnedTrayProcesses -InstallPath $root).Count -gt 0
    }
}

function Test-SupervisorMutexFree {
    # The supervisor owns this mutex from start to exit; the monitor probes it the same way.
    param([Parameter(Mandatory = $true)][string]$Name)
    $mutex = [Threading.Mutex]::new($false, $Name)
    try {
        $acquired = $false
        try { $acquired = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $acquired = $true }
        if ($acquired) { $mutex.ReleaseMutex() }
        return $acquired
    }
    finally { $mutex.Dispose() }
}

function Stop-OneDriveMonitorProcesses {
    # Asks sync to stop and gives the supervisor time to finish its batch before anything is killed.
    # A stop file that already exists (an operator or helper pause) is left exactly as it is.
    param(
        [Parameter(Mandatory = $true)][string]$InstallPath,
        [int]$SupervisorWaitSeconds = 180,
        [string]$SupervisorMutexName = ('Local\OneDriveMultiLibrarySync-' + [Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
    )
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $monitor = Join-Path $root 'OneDriveSyncMonitor.ps1'
    $backup = Join-Path $root 'OneDriveCloudBackup.ps1'
    $supervisor = Join-Path $root 'MultiLibrarySync.ps1'
    if (-not (Test-Path -LiteralPath $root -PathType Container)) { return }
    $backupStop = Join-Path $root 'cloud-backup.stop'
    if (-not (Test-Path -LiteralPath $backupStop)) { Set-OneDriveMonitorStopFile -Path $backupStop -Content 'disabled' }
    $supervisorStop = Join-Path $root 'libraries\supervisor.stop'
    if ((Test-Path -LiteralPath (Join-Path $root 'libraries') -PathType Container) -and -not (Test-Path -LiteralPath $supervisorStop)) {
        # Names this process, so the monitor resumes sync if this process dies before it does.
        Set-OneDriveMonitorStopFile -Path $supervisorStop -Content ('interactive {0} {1}' -f $PID, [DateTime]::UtcNow.ToString('o'))
    }
    $deadline = [DateTime]::UtcNow.AddSeconds($SupervisorWaitSeconds)
    while ([DateTime]::UtcNow -lt $deadline -and @(Get-OwnedScriptProcesses -ScriptPath $supervisor).Count -and
        -not (Test-SupervisorMutexFree -Name $SupervisorMutexName)) {
        Start-Sleep -Milliseconds 500
    }

    $task = Get-OwnedMonitorTask -InstallPath $root
    if ($task) { Stop-ScheduledTask -TaskName $task.TaskName -TaskPath $task.TaskPath -ErrorAction SilentlyContinue }
    $currentSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    foreach ($process in @(Get-OwnedScriptProcesses -ScriptPath $monitor, $backup, $supervisor)) {
        try { $owner = Invoke-CimMethod -InputObject $process -MethodName GetOwnerSid -ErrorAction Stop }
        catch {
            if (-not (Test-MonitorProcessStillRunning -ProcessId ([int]$process.ProcessId) -MonitorPath $monitor -BackupPath $backup)) { continue }
            throw "Cannot verify owner of process $($process.ProcessId); refusing incomplete cleanup."
        }
        if ($owner.Sid -ne $currentSid) { continue }
        Stop-Process -Id $process.ProcessId -Force -ErrorAction Stop
        $stopDeadline = [DateTime]::UtcNow.AddSeconds(5)
        while ([DateTime]::UtcNow -lt $stopDeadline -and (Test-MonitorProcessStillRunning -ProcessId ([int]$process.ProcessId) -MonitorPath $monitor -BackupPath $backup)) {
            Start-Sleep -Milliseconds 200
        }
        if (Test-MonitorProcessStillRunning -ProcessId ([int]$process.ProcessId) -MonitorPath $monitor -BackupPath $backup) {
            throw "Owned process $($process.ProcessId) did not stop; refusing incomplete cleanup."
        }
    }
    # The tray exe stays locked until the old tray has fully exited.
    foreach ($process in @(Get-OwnedTrayProcesses -InstallPath $root)) {
        Stop-Process -Id $process.Id -Force -ErrorAction Stop
        if (-not $process.WaitForExit(10000)) { throw "Tray process $($process.Id) did not exit." }
    }
}

function Stop-OneDriveMonitorInstances {
    # Uninstall: stop everything this install runs, then remove its scheduled task and startup entries.
    param([Parameter(Mandatory = $true)][string]$InstallPath, [int]$SupervisorWaitSeconds = 180)
    if (-not (Test-SafeMonitorInstallPath -InstallPath $InstallPath)) {
        throw 'Refusing to clean instances outside the current-user LOCALAPPDATA install folder.'
    }
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $instances = Get-OneDriveMonitorInstances -InstallPath $root
    Stop-OneDriveMonitorProcesses -InstallPath $root -SupervisorWaitSeconds $SupervisorWaitSeconds
    if ($instances.TaskXml) { Unregister-ScheduledTask -TaskName $instances.TaskName -TaskPath $instances.TaskPath -Confirm:$false -ErrorAction Stop }
    foreach ($entry in $instances.Run.PSObject.Properties) {
        if ($entry.Value) { Remove-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name $entry.Name -ErrorAction Stop }
    }
}

function Start-OneDriveMonitor {
    # Ensures one monitor runs, and waits until it does. A task start is ignored by Task Scheduler
    # while the task already runs, and the wait keeps a caller from starting a second copy.
    param([Parameter(Mandatory = $true)][string]$InstallPath, [int]$WaitSeconds = 30)
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $monitor = Join-Path $root 'OneDriveSyncMonitor.ps1'
    $config = Join-Path $root 'config.json'
    if (-not (Test-Path -LiteralPath $monitor -PathType Leaf) -or -not (Test-Path -LiteralPath $config -PathType Leaf)) { return }
    if (@(Get-OwnedScriptProcesses -ScriptPath $monitor).Count) { return }
    $task = Get-OwnedMonitorTask -InstallPath $root
    if ($task) { Start-ScheduledTask -TaskName $task.TaskName -TaskPath $task.TaskPath -ErrorAction Stop }
    else {
        # Where Task Scheduler is refused, the startup entry holds the monitor's command line.
        $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -ConfigPath "{1}"' -f $monitor, $config
        $entry = [string](Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -ErrorAction SilentlyContinue).OneDriveSyncMonitor
        $recorded = [regex]::Match($entry, '^"[^"]+"\s+(.+)$')
        if ($recorded.Success -and (Test-MonitorScriptCommand -CommandLine $entry -ScriptPath $monitor)) { $arguments = $recorded.Groups[1].Value }
        Start-Process -FilePath $powershell -ArgumentList $arguments -WorkingDirectory $root -WindowStyle Hidden -ErrorAction Stop | Out-Null
    }
    $deadline = [DateTime]::UtcNow.AddSeconds($WaitSeconds)
    while (-not @(Get-OwnedScriptProcesses -ScriptPath $monitor).Count) {
        if ([DateTime]::UtcNow -ge $deadline) { throw "The monitor did not start within $WaitSeconds s." }
        Start-Sleep -Milliseconds 500
    }
}

function Restore-OneDriveMonitorInstances {
    # Converges on recorded instances: stop files, startup entries and scheduled task exactly as
    # recorded, then whatever was on is running again. Safe to repeat. Returns what failed.
    param([Parameter(Mandatory = $true)][string]$InstallPath, [Parameter(Mandatory = $true)]$Instances)
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    $failures = @()
    try {
        Set-OneDriveMonitorStopFile -Path (Join-Path $root 'libraries\supervisor.stop') -Content $Instances.SupervisorStop
        Set-OneDriveMonitorStopFile -Path (Join-Path $root 'cloud-backup.stop') -Content $Instances.BackupStop
    }
    catch { $failures += "stop files: $($_.Exception.Message)" }
    try {
        $current = Get-ItemProperty -LiteralPath $runKey -ErrorAction Stop
        foreach ($entry in $Instances.Run.PSObject.Properties) {
            $have = [string]$current.($entry.Name)
            if ($null -eq $entry.Value) { if ($have) { Remove-ItemProperty -LiteralPath $runKey -Name $entry.Name -ErrorAction Stop } }
            elseif ($have -cne $entry.Value) { Set-ItemProperty -LiteralPath $runKey -Name $entry.Name -Value $entry.Value -ErrorAction Stop }
        }
    }
    catch { $failures += "startup entries: $($_.Exception.Message)" }
    try {
        if ($Instances.TaskXml) {
            Register-ScheduledTask -TaskName $Instances.TaskName -TaskPath $Instances.TaskPath -Xml $Instances.TaskXml -Force -ErrorAction Stop | Out-Null
        }
        else {
            $task = Get-OwnedMonitorTask -InstallPath $root
            if ($task) { Unregister-ScheduledTask -TaskName $task.TaskName -TaskPath $task.TaskPath -Confirm:$false -ErrorAction Stop }
        }
    }
    catch { $failures += "scheduled task: $($_.Exception.Message)" }

    # Sync first, so the monitor's first check does not report a stopped supervisor.
    foreach ($sync in @(
        @{ Name = 'MultiLibrarySync.ps1'; On = ($Instances.Run.OneDriveMultiLibrarySync -and $null -eq $Instances.SupervisorStop) },
        @{ Name = 'OneDriveCloudBackup.ps1'; On = ($Instances.Run.OneDriveCloudBackup -and $null -eq $Instances.BackupStop -and
            (Test-Path -LiteralPath (Join-Path $root 'cloud-backup.json') -PathType Leaf)) }
    )) {
        $path = Join-Path $root $sync.Name
        if (-not $sync.On -or @(Get-OwnedScriptProcesses -ScriptPath $path).Count) { continue }
        try { & $path -Enable | Out-Null }
        catch { $failures += "$($sync.Name) -Enable: $($_.Exception.Message)" }
    }
    if ($Instances.TaskXml -or $Instances.Run.OneDriveSyncMonitor) {
        try { Start-OneDriveMonitor -InstallPath $root }
        catch { $failures += "monitor: $($_.Exception.Message)" }
    }
    if ($Instances.TrayRunning -and -not @(Get-OwnedTrayProcesses -InstallPath $root).Count) {
        try { Start-Process -FilePath (Join-Path $root 'OneDriveSyncMonitorTray.exe') -WindowStyle Hidden -ErrorAction Stop | Out-Null }
        catch { $failures += "tray: $($_.Exception.Message)" }
    }
    return $failures
}

function Read-OneDriveMonitorJournal {
    param([Parameter(Mandatory = $true)][string]$InstallPath)
    $path = Join-Path $InstallPath '.previous\journal.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $null }
    try { return [IO.File]::ReadAllText($path) | ConvertFrom-Json }
    catch { throw "The update journal cannot be read; inspect it before updating again: $path" }
}

function Save-OneDriveMonitorJournal {
    param([Parameter(Mandatory = $true)][string]$InstallPath, [Parameter(Mandatory = $true)]$Journal)
    $path = Join-Path ([IO.Path]::GetFullPath($InstallPath)) '.previous\journal.json'
    $temporary = $path + '.tmp'
    [IO.File]::WriteAllText($temporary, ($Journal | ConvertTo-Json -Depth 6))
    if (Test-Path -LiteralPath $path) { [IO.File]::Replace($temporary, $path, [NullString]::Value) } else { [IO.File]::Move($temporary, $path) }
}

function Remove-OneDriveMonitorPrevious {
    param([Parameter(Mandatory = $true)][string]$InstallPath)
    $previous = Join-Path $InstallPath '.previous'
    $item = Get-Item -LiteralPath $previous -Force -ErrorAction SilentlyContinue
    if (-not $item) { return }
    if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Refusing to remove a reparse point: $previous" }
    Remove-Item -LiteralPath $previous -Recurse -Force
}

function Backup-OneDriveMonitorProgram {
    # Copies the program files (never config, state, logs, libraries\, recovery\ or the Graph
    # runtime) to .previous and records their hashes. The journal is written last: without it the
    # backup is incomplete and nothing has been stopped or changed yet.
    param([Parameter(Mandatory = $true)][string]$InstallPath)
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $previous = Join-Path $root '.previous'
    Remove-OneDriveMonitorPrevious -InstallPath $root
    New-Item -ItemType Directory -Path $previous -Force | Out-Null
    $files = [ordered]@{}
    foreach ($name in Get-OneDriveMonitorProgramFiles) {
        $source = Join-Path $root $name
        $files[$name] = $null
        if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { continue }
        Copy-Item -LiteralPath $source -Destination (Join-Path $previous $name)
        $hash = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
        if ((Get-FileHash -LiteralPath (Join-Path $previous $name) -Algorithm SHA256).Hash -ne $hash) { throw "Backup of $name does not match the installed file." }
        $files[$name] = $hash
    }
    $version = ''
    try { $version = [string]([IO.File]::ReadAllText((Join-Path $root 'version.json')) | ConvertFrom-Json).version } catch { }
    $journal = [pscustomobject]@{ Phase = 'Backed'; Version = $version; Files = [pscustomobject]$files; Instances = $null }
    Save-OneDriveMonitorJournal -InstallPath $root -Journal $journal
    return $journal
}

function Undo-OneDriveMonitorUpdate {
    # Brings back the program files and the instances recorded before an update, whatever phase it
    # stopped in. Safe to repeat after a crash at any point. Returns what could not be restored;
    # .previous is removed only when everything was.
    param([Parameter(Mandatory = $true)][string]$InstallPath, [int]$SupervisorWaitSeconds = 180)
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $previous = Join-Path $root '.previous'
    if (-not (Test-Path -LiteralPath $previous)) { return @() }
    $journal = Read-OneDriveMonitorJournal -InstallPath $root
    $failures = @()
    if ($journal -and $journal.Phase -in @('Copying', 'Installed', 'RollingBack')) {
        $journal.Phase = 'RollingBack'
        Save-OneDriveMonitorJournal -InstallPath $root -Journal $journal
        # Files are restored only under stopped processes; if that fails, this throws and .previous stays.
        Stop-OneDriveMonitorProcesses -InstallPath $root -SupervisorWaitSeconds $SupervisorWaitSeconds
        foreach ($file in $journal.Files.PSObject.Properties) {
            $target = Join-Path $root $file.Name
            try {
                if ($null -eq $file.Value) {
                    if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Force }
                    continue
                }
                if (-not (Test-Path -LiteralPath $target -PathType Leaf) -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $file.Value) {
                    Copy-Item -LiteralPath (Join-Path $previous $file.Name) -Destination $target -Force
                }
                if ((Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -ne $file.Value) { throw 'content differs after the copy' }
            }
            catch { $failures += "file $($file.Name): $($_.Exception.Message)" }
        }
    }
    if ($journal -and $journal.Instances) { $failures += @(Restore-OneDriveMonitorInstances -InstallPath $root -Instances $journal.Instances) }
    if (-not $failures.Count) { Remove-OneDriveMonitorPrevious -InstallPath $root }
    return $failures
}

function Disable-OneDriveMonitorLegacyAutoUpdate {
    # A monitor before 1.8.0 keeps no record of a failed update and checks again at every start, so
    # after a rollback to it the same install would run again at once, and again. Turns its automatic
    # updates off (config.json AutoUpdateEnabled, with AutoUpdateOffReason) and logs why. The dashboard,
    # or the next successful install, turns them back on. Updates already off with a reason were turned
    # off here before; the reason is replaced by this one. Returns $true when updates are off for this reason.
    param([Parameter(Mandatory = $true)][string]$InstallPath, [string]$Version, [string]$Reason)
    $parsed = $null
    if (-not [Version]::TryParse($Version, [ref]$parsed) -or $parsed -ge [Version]'1.8.0') { return $false }
    $path = Join-Path $InstallPath 'config.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $false }
    $config = [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) | ConvertFrom-Json
    # Turned off by a person: left as it is.
    if ($null -ne $config.AutoUpdateEnabled -and -not [bool]$config.AutoUpdateEnabled -and [string]::IsNullOrWhiteSpace([string]$config.AutoUpdateOffReason)) { return $false }
    $config | Add-Member -NotePropertyName AutoUpdateEnabled -NotePropertyValue $false -Force
    $config | Add-Member -NotePropertyName AutoUpdateOffReason -NotePropertyValue ('{0:u} {1}' -f [DateTime]::UtcNow, $Reason) -Force
    $temporary = $path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    try {
        [IO.File]::WriteAllText($temporary, ($config | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $true))
        [IO.File]::Replace($temporary, $path, [NullString]::Value)
    }
    finally { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
    $line = '{0} WARN installer: automatic updates turned off: {1}. Version {2} would retry the update at every monitor start; turn automatic updates back on from the dashboard once the cause is fixed.' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Reason, $Version
    try { Add-Content -LiteralPath (Join-Path $InstallPath 'monitor.log') -Value $line -Encoding UTF8 } catch { }
    return $true
}

function Enter-OneDriveMonitorInstallLock {
    # One install, repair or rollback at a time for this user: two at once stop, copy and restore over
    # each other and leave a mixed install. Returns the held mutex, or $null when another one holds it.
    # The same thread takes it again without waiting (an updater that runs setup, which runs the installer).
    [CmdletBinding()]
    param([string]$Name = ('Local\OneDriveSyncMonitorInstall-' + [Security.Principal.WindowsIdentity]::GetCurrent().User.Value), [int]$WaitSeconds = 0)
    $mutex = [Threading.Mutex]::new($false, $Name)
    $held = $false
    # Abandoned: the installer that held it died; the journal it left is repaired under this lock.
    try { $held = $mutex.WaitOne([TimeSpan]::FromSeconds($WaitSeconds)) } catch [Threading.AbandonedMutexException] { $held = $true }
    if ($held) { return $mutex }
    $mutex.Dispose()
    return $null
}

function Exit-OneDriveMonitorInstallLock {
    param($Lock)
    if ($null -eq $Lock) { return }
    try { $Lock.ReleaseMutex() } catch { }
    $Lock.Dispose()
}

function Test-OneDriveMonitorUpdateStage {
    # True when a package runs from an update staging folder of this install,
    # <install>\.OneDriveSyncMonitor-update-<32 hex>\extracted: every updater, 1.7.x included, runs the
    # release from there, and a person never does. Updaters before 1.8.0 do not pass -FromUpdater.
    param([string]$PackageRoot, [string]$InstallPath)
    try {
        $package = [IO.Path]::GetFullPath($PackageRoot).TrimEnd('\')
        $stage = Split-Path -Parent $package
        return ((Split-Path -Leaf $package) -eq 'extracted' -and (Split-Path -Leaf $stage) -cmatch '^\.OneDriveSyncMonitor-update-[0-9a-f]{32}$' -and
            (Split-Path -Parent $stage) -ieq [IO.Path]::GetFullPath($InstallPath).TrimEnd('\'))
    }
    catch { return $false }
}

function Send-OneDriveMonitorUpdateFailureAlert {
    # A monitor before 1.8.0 started an update that failed: it keeps no record of the failure and sends no
    # alert, and its automatic updates are now off, so a person is told once, by webhook. Sent with the
    # alert code of the release being installed (its OneDriveSyncMonitor.ps1, loaded only) and the
    # installed config.json (webhook, computer name, IT email). In its own process: it never throws, never
    # holds up a rollback (call it after one) and is stopped after TimeoutSeconds. Returns $true when sent.
    param([string]$InstallPath, [string]$PackageRoot, [string]$TargetVersion, [string]$Outcome, [string]$Reason, [int]$TimeoutSeconds = 30)
    $sent = $false
    try {
        $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
        $monitor = Join-Path $PackageRoot 'OneDriveSyncMonitor.ps1'
        if (-not (Test-Path -LiteralPath $monitor -PathType Leaf) -or -not (Test-Path -LiteralPath (Join-Path $root 'config.json') -PathType Leaf)) { return $false }
        $quote = { param([string]$Text) "'" + $Text.Replace("'", "''") + "'" }
        $lines = @(
            ('The update to {0} failed; {1}.' -f $TargetVersion, $Outcome),
            'Automatic updates are now off, so this version will not try the update again on its own.',
            ('Reason: {0}' -f $Reason),
            'Fix the cause, then run setup again or turn automatic updates back on from the dashboard.')
        $script = @'
$ErrorActionPreference = 'Stop'
try {
    . __MONITOR__ -LoadFunctionsOnly -ConfigPath __CONFIG__ -LogPath __LOG__ -StatePath __STATE__ -CloudStatePath __CLOUD__
    $config = Get-MonitorConfig
    $computer = if ([string]::IsNullOrWhiteSpace([string]$config.ComputerName)) { $env:COMPUTERNAME } else { [string]$config.ComputerName }
    $lines = @(__LINES__)
    $result = [pscustomobject]@{ Status = 'Failed'; Subject = __SUBJECT__; Lines = $lines
        TimestampUtc = [DateTime]::UtcNow.ToString('o'); TimestampLocal = [DateTimeOffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz')
        Computer = $computer; Text = ('UPDATE FAILED | OneDrive monitor | ' + $computer + ' | ' + ($lines -join ' ')); Issues = @(); Accounts = @() }
    if (Send-WebhookAlert -Url ([string]$config.WebhookUrl) -Result $result -Reason 'Automatic update failed' -SendItEmail ([bool]$config.NotifyItEmailEnabled)) { exit 0 }
}
catch { }
exit 1
'@
        $script = $script.Replace('__MONITOR__', (& $quote $monitor)).Replace('__CONFIG__', (& $quote (Join-Path $root 'config.json'))).
            Replace('__LOG__', (& $quote (Join-Path $root 'monitor.log'))).Replace('__STATE__', (& $quote (Join-Path $root 'state.json'))).
            Replace('__CLOUD__', (& $quote (Join-Path $root 'cloud-backup-state.json'))).
            Replace('__SUBJECT__', (& $quote ('OneDrive Sync Monitor update to {0} failed' -f $TargetVersion))).
            Replace('__LINES__', (@($lines | ForEach-Object { & $quote $_ }) -join ', '))
        $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script))
        $info = [Diagnostics.ProcessStartInfo]::new($powershell, ('-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand ' + $encoded))
        $info.UseShellExecute = $false
        $info.CreateNoWindow = $true
        $process = [Diagnostics.Process]::Start($info)
        try {
            if ($process.WaitForExit($TimeoutSeconds * 1000)) { $sent = $process.ExitCode -eq 0 }
            else { try { $process.Kill() } catch { } }
        }
        finally { $process.Dispose() }
    }
    catch { $sent = $false }
    $line = '{0} INFO installer: update failure alert {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $(if ($sent) { 'sent' } else { 'not sent (no webhook, or it failed; see the webhook line)' })
    try { if ($InstallPath) { Add-Content -LiteralPath (Join-Path $InstallPath 'monitor.log') -Value $line -Encoding UTF8 } } catch { }
    return $sent
}

function Stop-OneDriveMonitorLegacyUpdateRetry {
    # An updater started this release and it failed before its backup, so nothing was changed. A monitor
    # before 1.8.0 would start the same update again at every start: its automatic updates go off and a
    # person is told once. Never throws.
    param([string]$InstallPath, [string]$PackageRoot, [string]$TargetVersion, [string]$Reason)
    $installed = ''
    try { $installed = [string]([IO.File]::ReadAllText((Join-Path $InstallPath 'version.json')) | ConvertFrom-Json).version } catch { }
    $turnedOff = $false
    try { $turnedOff = Disable-OneDriveMonitorLegacyAutoUpdate -InstallPath $InstallPath -Version $installed -Reason ("the update to $TargetVersion failed: " + $Reason) }
    catch { Write-Warning "Automatic updates could not be turned off: $($_.Exception.Message)" }
    if ($turnedOff) {
        $null = Send-OneDriveMonitorUpdateFailureAlert -InstallPath $InstallPath -PackageRoot $PackageRoot -TargetVersion $TargetVersion -Outcome "version $installed still runs, nothing was changed" -Reason $Reason
    }
}

function Read-OneDriveMonitorLog {
    param([Parameter(Mandatory = $true)][string]$Path, [long]$Offset)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
    try {
        # A log rotated since $Offset was taken is read from its start.
        if ($stream.Length -lt $Offset) { $Offset = 0 }
        [void]$stream.Seek($Offset, [IO.SeekOrigin]::Begin)
        return [IO.StreamReader]::new($stream, [Text.Encoding]::UTF8).ReadToEnd()
    }
    finally { $stream.Dispose() }
}

function Wait-OneDriveMonitorStart {
    # True once monitor.log, after $LogOffset, shows the monitor starting with $Version while a
    # monitor process runs. A second monitor exits without that line, so a process alone is not enough.
    param(
        [Parameter(Mandatory = $true)][string]$InstallPath,
        [Parameter(Mandatory = $true)][string]$Version,
        [long]$LogOffset,
        [int]$TimeoutSeconds = 180
    )
    $root = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    $log = Join-Path $root 'monitor.log'
    $monitor = Join-Path $root 'OneDriveSyncMonitor.ps1'
    $pattern = 'monitor started \(version=' + [regex]::Escape($Version) + '[,)]'
    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
    while ($true) {
        # A log the monitor holds at this instant is read again on the next pass.
        $text = try { Read-OneDriveMonitorLog -Path $log -Offset $LogOffset } catch { '' }
        if ($text -match $pattern -and @(Get-OwnedScriptProcesses -ScriptPath $monitor).Count) { return $true }
        if ([DateTime]::UtcNow -ge $deadline) { return $false }
        Start-Sleep -Seconds 1
    }
}
