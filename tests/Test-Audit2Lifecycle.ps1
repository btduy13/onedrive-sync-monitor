# Audit 2, lifecycle: install, unattended upgrade from 1.7.28 and rollback fail loudly and never leave
# a mixed or looping install. L2 one installer at a time, and updates off before a crash repair restarts
# a 1.7.x monitor; L3 a failure before the backup also stops a 1.7.x monitor retrying; L4 a MultiLibrary
# retry turns updates back on; L1 one alert after an updater-started rollback to 1.7.x; L6 the one-file
# installer cleans its cache on failure. Built on the test doubles of Test-UpdateSafety.ps1.
param(
    [string]$SourceRoot = (Split-Path -Parent $PSScriptRoot),
    # Where `git show` finds the 1.7.28 updater; differs from SourceRoot when a scratch copy is tested.
    [string]$GitRoot = '',
    [string]$OldUpdaterCommit = 'f5511ef',
    # The updater that installs 1.8.1 on a 1.8.0 install.
    [string]$Updater180Commit = '7a2fb33',
    [string[]]$Only = @(),
    [switch]$ShowOutput
)
$ErrorActionPreference = 'Stop'
if (-not $GitRoot) { $GitRoot = $SourceRoot }
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# Every install, task, startup entry and process here is a test double under a fresh temp folder.
# Task Scheduler and the Run key are in-memory fakes; Start-Process and Stop-Process refuse anything
# outside the test folder; COM (shortcuts) is blocked. Mutex names are unique to this run, and every
# wait that would probe the real supervisor mutex is set to 0 s, except the wait test, which names its own.
# Under LOCALAPPDATA: the uninstaller only cleans install folders there (also when a runner redirects it).
$testRoot = [IO.Path]::GetFullPath((Join-Path $env:LOCALAPPDATA ('Temp\OdsmAudit2Lifecycle-' + [guid]::NewGuid().ToString('N'))))
New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
$powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$runId = [guid]::NewGuid().ToString('N')
$monitorMutex = 'Local\OdsmTestMonitor-' + $runId
$supervisorMutex = 'Local\OdsmTestSupervisor-' + $runId
$global:OdsmTestStubs = $true
# Loaded up front and globally: a module auto-loaded inside the installer would land in the
# installer's own scope and hide the fakes below from it.
Import-Module ScheduledTasks -Global
$PSDefaultParameterValues['*:SupervisorWaitSeconds'] = 0
$PSDefaultParameterValues['*:VerifySeconds'] = 30
# The install lock is unique to this run too.
$installLockName = 'Local\OdsmTestInstall-' + $runId
$PSDefaultParameterValues['Enter-OneDriveMonitorInstallLock:Name'] = $installLockName
. (Join-Path $SourceRoot 'Manage-OneDriveSyncMonitorInstances.ps1')

function Test-UnderTestRoot([string]$Text) { $Text.IndexOf($testRoot, [StringComparison]::OrdinalIgnoreCase) -ge 0 }

function Get-ProcessText([int]$Id) {
    $p = Get-CimInstance Win32_Process -Filter ("ProcessId = {0}" -f $Id) -ErrorAction SilentlyContinue
    if ($p) { [string]$p.CommandLine + ' ' + [string]$p.ExecutablePath } else { $null }
}

# --- Fakes -------------------------------------------------------------------------------

function Start-Process {
    [CmdletBinding()]
    param([Parameter(Position = 0)][string]$FilePath, [Parameter(Position = 1)][string[]]$ArgumentList,
        [string]$WorkingDirectory, $WindowStyle, [switch]$PassThru, [switch]$Wait)
    if (-not (Test-UnderTestRoot ($FilePath + ' ' + ($ArgumentList -join ' ')))) { throw "Test refused to start a process outside the test folder: $FilePath" }
    Microsoft.PowerShell.Management\Start-Process @PSBoundParameters
}

function Stop-Process {
    [CmdletBinding()]
    param([Parameter(Position = 0)][int[]]$Id, [switch]$Force)
    foreach ($one in $Id) {
        $text = Get-ProcessText $one
        if ($null -eq $text) { continue }
        if (-not (Test-UnderTestRoot $text)) { throw "Test refused to stop process $one outside the test folder." }
        $global:OdsmStopLog.Add([pscustomobject]@{ Utc = [DateTime]::UtcNow; Id = $one; Text = $text })
        if ($global:OdsmFailStop -and $text -like $global:OdsmFailStop) { throw "simulated: process $one could not be stopped" }
        Microsoft.PowerShell.Management\Stop-Process -Id $one -Force
    }
}

function New-Object {
    [CmdletBinding()]
    param([Parameter(Position = 0)][string]$TypeName, [Parameter(Position = 1)][object[]]$ArgumentList, [string]$ComObject, [hashtable]$Property)
    if ($ComObject) { throw "Test blocked COM object $ComObject." }
    Microsoft.PowerShell.Utility\New-Object @PSBoundParameters
}

function Test-RunKey([string[]]$Path) { (@($Path) -join '') -match '\\CurrentVersion\\Run$' }

function Get-ItemProperty {
    [CmdletBinding()]
    param([Parameter(Position = 0)][string[]]$Path, [string[]]$LiteralPath, [Parameter(Position = 1)][string[]]$Name)
    if (-not (Test-RunKey ($Path + $LiteralPath))) { return Microsoft.PowerShell.Management\Get-ItemProperty @PSBoundParameters }
    $values = [ordered]@{}
    foreach ($key in $global:FakeRun.Keys) { if (-not $Name -or $key -in $Name) { $values[$key] = $global:FakeRun[$key] } }
    if ($Name -and -not $values.Count) { return }
    [pscustomobject]$values
}

function Set-ItemProperty {
    [CmdletBinding()]
    param([Parameter(Position = 0)][string[]]$Path, [string[]]$LiteralPath, [string]$Name, $Value)
    if (-not (Test-RunKey ($Path + $LiteralPath))) { throw "Test blocked Set-ItemProperty on $Path$LiteralPath" }
    $global:FakeRun[$Name] = [string]$Value
    $global:OdsmCalls.Add("run-set:$Name")
}

function Remove-ItemProperty {
    [CmdletBinding()]
    param([Parameter(Position = 0)][string[]]$Path, [string[]]$LiteralPath, [string]$Name)
    if (-not (Test-RunKey ($Path + $LiteralPath))) { throw "Test blocked Remove-ItemProperty on $Path$LiteralPath" }
    if (-not $global:FakeRun.Contains($Name)) { throw "Property $Name does not exist." }
    $global:FakeRun.Remove($Name)
    $global:OdsmCalls.Add("run-remove:$Name")
}

function New-TaskXml([string]$Description, [string]$Arguments) {
    '<?xml version="1.0" encoding="UTF-16"?><Task><RegistrationInfo><Description>{0}</Description></RegistrationInfo><Actions><Exec><Command>{1}</Command><Arguments>{2}</Arguments></Exec></Actions></Task>' -f
        [Security.SecurityElement]::Escape($Description), [Security.SecurityElement]::Escape($powershell), [Security.SecurityElement]::Escape($Arguments)
}

function Get-ScheduledTask {
    [CmdletBinding()]
    param([string]$TaskName, [string]$TaskPath)
    if ($TaskName -ne 'OneDrive Sync Monitor' -or -not $global:FakeTask) { return }
    [pscustomobject]@{
        TaskName = $global:FakeTask.TaskName; TaskPath = $global:FakeTask.TaskPath
        Principal = [pscustomobject]@{ UserId = [Security.Principal.WindowsIdentity]::GetCurrent().Name }
        Actions = @([pscustomobject]@{ Arguments = $global:FakeTask.Arguments })
    }
}

function Export-ScheduledTask {
    [CmdletBinding()]
    param([string]$TaskName, [string]$TaskPath)
    $global:FakeTask.Xml
}

function Register-ScheduledTask {
    [CmdletBinding()]
    param([string]$TaskName, [string]$TaskPath = '\', [string]$Xml, $Action, $Trigger, $Principal, $Settings, [switch]$Force)
    if ($TaskName -ne 'OneDrive Sync Monitor') { throw "Test refused to register task $TaskName" }
    if ($global:OdsmDenyTasks) { throw 'Access is denied.' }
    if ($Xml) { $arguments = [string]([xml]$Xml).Task.Actions.Exec.Arguments }
    else { $arguments = [string]$Action.Arguments; $Xml = New-TaskXml -Description 'registered by installer' -Arguments $arguments }
    $global:FakeTask = @{ TaskName = $TaskName; TaskPath = $TaskPath; Xml = $Xml; Arguments = $arguments }
    $global:OdsmCalls.Add('register-task')
    [pscustomobject]@{ TaskName = $TaskName }
}

function Unregister-ScheduledTask {
    [CmdletBinding()]
    param([string]$TaskName, [string]$TaskPath, [switch]$Confirm)
    $global:FakeTask = $null
    $global:OdsmCalls.Add('unregister-task')
}

function Test-FakeTaskRunning {
    $run = $global:FakeTaskRun
    if (-not $run) { return $false }
    if (-not $run.Wrapper.HasExited) { return $true }
    if (-not (Test-Path -LiteralPath $run.PidFile)) { return $false }
    $null -ne (Get-ProcessText ([int][IO.File]::ReadAllText($run.PidFile)))
}

# Like Task Scheduler: returns at once, the process appears a moment later, and a start while the
# task runs is ignored.
function Start-ScheduledTask {
    [CmdletBinding()]
    param([string]$TaskName, [string]$TaskPath)
    if (-not $global:FakeTask) { throw 'The system cannot find the file specified.' }
    if ($global:ProbeInstall) { $global:ProbeResults.Add([pscustomobject]@{ Legacy = (Invoke-LegacyUpdateCheck $global:ProbeInstall); Version = [IO.File]::ReadAllText((Join-Path $global:ProbeInstall 'version.json')); Auto = ([IO.File]::ReadAllText((Join-Path $global:ProbeInstall 'config.json')) | ConvertFrom-Json).AutoUpdateEnabled }) }
    $global:OdsmCalls.Add('start-task')
    if (Test-FakeTaskRunning) { return }
    $pidFile = Join-Path $testRoot ('task-' + [guid]::NewGuid().ToString('N') + '.pid')
    $script = "Start-Sleep -Milliseconds 1500; `$p = Start-Process -FilePath '{0}' -ArgumentList '{1}' -WindowStyle Hidden -PassThru; [IO.File]::WriteAllText('{2}', [string]`$p.Id)" -f
        $powershell, $global:FakeTask.Arguments.Replace("'", "''"), $pidFile
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script))
    $wrapper = Microsoft.PowerShell.Management\Start-Process -FilePath $powershell -ArgumentList "-NoProfile -WindowStyle Hidden -EncodedCommand $encoded" -WindowStyle Hidden -PassThru
    $global:OdsmWrappers.Add($wrapper)
    $global:FakeTaskRun = @{ Wrapper = $wrapper; PidFile = $pidFile }
}

function Stop-ScheduledTask {
    [CmdletBinding()]
    param([string]$TaskName, [string]$TaskPath)
    $global:OdsmCalls.Add('stop-task')
    $run = $global:FakeTaskRun
    $global:FakeTaskRun = $null
    if (-not $run) { return }
    if (-not $run.Wrapper.HasExited) { $run.Wrapper.Kill() }
    if (Test-Path -LiteralPath $run.PidFile) {
        $taskPid = [int][IO.File]::ReadAllText($run.PidFile)
        $text = Get-ProcessText $taskPid
        if ($text -and (Test-UnderTestRoot $text)) { Microsoft.PowerShell.Management\Stop-Process -Id $taskPid -Force }
    }
}

# Checked from a nested script, as the installer and updater see them, before anything runs.
$stubbed = @('Start-Process', 'Stop-Process', 'New-Object', 'Get-ItemProperty', 'Set-ItemProperty', 'Remove-ItemProperty',
    'Get-ScheduledTask', 'Export-ScheduledTask', 'Register-ScheduledTask', 'Unregister-ScheduledTask', 'Start-ScheduledTask', 'Stop-ScheduledTask')
$probe = Join-Path $testRoot 'probe.ps1'
[IO.File]::WriteAllText($probe, 'param($Names) $null = New-ScheduledTaskAction -Execute x.exe; foreach ($n in $Names) { $c = Get-Command $n; if ($c.CommandType -ne ''Function'' -or $c.ModuleName) { $n } }')
$leaks = @(& $probe -Names $stubbed)
if ($leaks.Count) { Remove-Item -LiteralPath $testRoot -Recurse -Force; throw "Test doubles do not reach the scripts: $($leaks -join ', ')" }

# --- Test doubles of the program ---------------------------------------------------------

$monitorTemplate = @'
param([string]$ConfigPath, [int]$IntervalSeconds = 60, [int]$StallMinutes = 15, [int]$ReminderMinutes = 60)
# build __BUILD__
$log = Join-Path $PSScriptRoot 'monitor.log'
function Write-DummyLog([string]$Text) {
    for ($i = 0; $i -lt 100; $i++) {
        try { [IO.File]::AppendAllText($log, ('{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Text) + "`r`n"); return }
        catch { Start-Sleep -Milliseconds 50 }
    }
}
$version = [string]([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'version.json')) | ConvertFrom-Json).version
$mutex = [Threading.Mutex]::new($false, '__MONITOR_MUTEX__')
$held = $false
try { $held = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $held = $true }
if (-not $held) { Write-DummyLog "INFO second monitor refused (pid=$PID)"; exit 0 }
if (-not __SILENT__) { Write-DummyLog "INFO monitor started (version=$version, interval=${IntervalSeconds}s, pid=$PID)" }
$deadline = [DateTime]::UtcNow.AddMinutes(10)
while ([DateTime]::UtcNow -lt $deadline -and (Get-Process -Id __TESTPID__ -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 300 }
'@

$supervisorTemplate = @'
param([switch]$Enable, [switch]$DiscoverOnly, [ValidateSet('Run', 'Release', 'Hold')][string]$Mode = 'Run',
    [string]$MutexName = '__SUPERVISOR_MUTEX__', [int]$HoldSeconds = 3)
# build __BUILD__
$stop = Join-Path $PSScriptRoot 'libraries\supervisor.stop'
$powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
if ($DiscoverOnly) { return [pscustomobject]@{ Name = 'Test'; SourceRoot = $PSScriptRoot; LibraryWebUrl = 'https://example.invalid/test'; Status = 'Discovered' } }
if ($Enable) {
    if (-not $global:OdsmTestStubs) { throw 'The test supervisor was enabled outside the test.' }
    if (__FAIL_ENABLE__) { throw 'stub enable failed' }
    Add-Content -LiteralPath (Join-Path $PSScriptRoot 'enable-calls.log') -Value 'supervisor'
    $arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}"' -f $PSCommandPath
    Set-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'OneDriveMultiLibrarySync' -Value ('"{0}" {1}' -f $powershell, $arguments)
    if (Test-Path -LiteralPath $stop) { Remove-Item -LiteralPath $stop -Force }
    Start-Process -FilePath $powershell -ArgumentList $arguments -WindowStyle Hidden
    return
}
$mutex = [Threading.Mutex]::new($false, $MutexName)
$held = $false
try { $held = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $held = $true }
if (-not $held) { exit 0 }
[IO.File]::WriteAllText((Join-Path $PSScriptRoot "supervisor-$PID.held"), [DateTime]::UtcNow.ToString('o'))
$deadline = [DateTime]::UtcNow.AddMinutes(10)
while ([DateTime]::UtcNow -lt $deadline -and (Get-Process -Id __TESTPID__ -ErrorAction SilentlyContinue)) {
    if (Test-Path -LiteralPath $stop) {
        if ($Mode -eq 'Hold') { Start-Sleep -Milliseconds 200; continue }
        if ($Mode -eq 'Release') { Start-Sleep -Seconds $HoldSeconds }
        [IO.File]::WriteAllText((Join-Path $PSScriptRoot "supervisor-$PID.released"), [DateTime]::UtcNow.ToString('o'))
        $mutex.ReleaseMutex()
        # Release mode keeps the process alive, so only the mutex can end the installer's wait.
        while ($Mode -eq 'Release' -and (Get-Process -Id __TESTPID__ -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 200 }
        exit 0
    }
    Start-Sleep -Milliseconds 200
}
'@

$backupTemplate = @'
param([switch]$Enable)
# build __BUILD__
$stop = Join-Path $PSScriptRoot 'cloud-backup.stop'
$powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
if ($Enable) {
    if (-not $global:OdsmTestStubs) { throw 'The test backup was enabled outside the test.' }
    Add-Content -LiteralPath (Join-Path $PSScriptRoot 'enable-calls.log') -Value 'backup'
    $arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}"' -f $PSCommandPath
    Set-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'OneDriveCloudBackup' -Value ('"{0}" {1}' -f $powershell, $arguments)
    if (Test-Path -LiteralPath $stop) { Remove-Item -LiteralPath $stop -Force }
    Start-Process -FilePath $powershell -ArgumentList $arguments -WindowStyle Hidden
    return
}
$deadline = [DateTime]::UtcNow.AddMinutes(10)
while ([DateTime]::UtcNow -lt $deadline -and -not (Test-Path -LiteralPath $stop) -and (Get-Process -Id __TESTPID__ -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 200 }
'@

$trayExe = Join-Path $testRoot 'bin\OneDriveSyncMonitorTray.exe'
New-Item -ItemType Directory -Path (Split-Path -Parent $trayExe) -Force | Out-Null
Add-Type -OutputType WindowsApplication -OutputAssembly $trayExe -TypeDefinition (@'
using System; using System.Diagnostics; using System.Threading;
public static class DummyTray {
    public static void Main() {
        DateTime end = DateTime.UtcNow.AddMinutes(10);
        while (DateTime.UtcNow < end) {
            try { Process.GetProcessById(__TESTPID__); } catch (ArgumentException) { return; }
            Thread.Sleep(500);
        }
    }
}
'@).Replace('__TESTPID__', [string]$PID)

$oldUpdater = (& git -C $GitRoot show ('{0}:Update-OneDriveSyncMonitor.ps1' -f $OldUpdaterCommit)) -join "`r`n"
Assert ($LASTEXITCODE -eq 0 -and $oldUpdater -match 'Start-InstalledMonitor') "Cannot read the $OldUpdaterCommit updater from $GitRoot"
# Only its update decision runs (Invoke-LegacyUpdateCheck), never its loop.
$oldMonitor = (& git -C $GitRoot show ('{0}:OneDriveSyncMonitor.ps1' -f $OldUpdaterCommit)) -join "`r`n"
Assert ($LASTEXITCODE -eq 0 -and $oldMonitor -match 'LastUpdateCheckUtc') "Cannot read the $OldUpdaterCommit monitor from $GitRoot"
# A 1.7.28 config.json, with a webhook protected for this user as the installer stores it.
$legacyConfig = [ordered]@{ WebhookUrlProtected = (ConvertTo-SecureString 'https://example.invalid/hook' -AsPlainText -Force | ConvertFrom-SecureString)
    ComputerName = 'PC01'; DiagnosticsStaleMinutes = 30; StallMinutes = 15; ReminderMinutes = 60; AutoUpdateEnabled = $true
    NotifyItEmailEnabled = $false; SafeRecoveryEnabled = $false; StallRestartEnabled = $true; Repository = 'test/test'; UpdateCheckHours = 24 }

# Fake Graph runtime for the multi-library setup: a manifest-only module, never the real SDK.
$graphSource = Join-Path $testRoot 'graph\Microsoft.Graph.Authentication\2.41.0'
New-Item -ItemType Directory -Path $graphSource -Force | Out-Null
[IO.File]::WriteAllText((Join-Path $graphSource 'Microsoft.Graph.Authentication.psd1'), "@{ ModuleVersion = '2.41.0' }")
Add-Type -AssemblyName System.IO.Compression.FileSystem
$graphZip = Join-Path $testRoot 'Graph.Authentication.zip'
[IO.Compression.ZipFile]::CreateFromDirectory((Join-Path $testRoot 'graph'), $graphZip)

function New-ProgramSet {
    param([string]$Dir, [string]$Version, [switch]$SilentMonitor, [switch]$FailEnable, [string]$UpdaterText, [switch]$MultiLibraryPackage)
    New-Item -ItemType Directory -Path $Dir -Force | Out-Null
    foreach ($name in Get-OneDriveMonitorProgramFiles) {
        $path = Join-Path $Dir $name
        switch ($name) {
            'OneDriveSyncMonitor.ps1' {
                [IO.File]::WriteAllText($path, $monitorTemplate.Replace('__BUILD__', $Version).Replace('__MONITOR_MUTEX__', $monitorMutex).
                    Replace('__SILENT__', $(if ($SilentMonitor) { '$true' } else { '$false' })).Replace('__TESTPID__', [string]$PID))
            }
            'MultiLibrarySync.ps1' {
                [IO.File]::WriteAllText($path, $supervisorTemplate.Replace('__BUILD__', $Version).Replace('__SUPERVISOR_MUTEX__', $supervisorMutex).
                    Replace('__FAIL_ENABLE__', $(if ($FailEnable) { '$true' } else { '$false' })).Replace('__TESTPID__', [string]$PID))
            }
            'OneDriveCloudBackup.ps1' { [IO.File]::WriteAllText($path, $backupTemplate.Replace('__BUILD__', $Version).Replace('__TESTPID__', [string]$PID)) }
            'OneDriveSyncMonitorTray.exe' { Copy-Item -LiteralPath $trayExe -Destination $path; [IO.File]::AppendAllText($path, "build $Version") }
            'version.json' { [IO.File]::WriteAllText($path, ('{{"version":"{0}"}}' -f $Version)) }
            'Update-OneDriveSyncMonitor.ps1' {
                $text = if ($UpdaterText) { $UpdaterText } else { [IO.File]::ReadAllText((Join-Path $SourceRoot $name)) }
                [IO.File]::WriteAllText($path, $text + "`r`n# build $Version`r`n")
            }
            { $_ -in @('Manage-OneDriveSyncMonitorInstances.ps1', 'Install-OneDriveSyncMonitor.ps1', 'Uninstall-OneDriveSyncMonitor.ps1', 'Setup-MultiLibrarySync.ps1') } {
                [IO.File]::WriteAllText($path, [IO.File]::ReadAllText((Join-Path $SourceRoot $name)) + "`r`n# build $Version`r`n")
            }
            default { [IO.File]::WriteAllText($path, $(if ($name -like '*.cmd') { "rem build $Version" } else { "# build $Version" })) }
        }
    }
    if ($MultiLibraryPackage) {
        Copy-Item -LiteralPath (Join-Path $SourceRoot 'Setup-CompanyOneDrive.ps1') -Destination $Dir
        Copy-Item -LiteralPath $graphZip -Destination $Dir
        [IO.File]::WriteAllText((Join-Path $Dir 'GraphDependency.json'),
            ('{{"Version":"2.41.0","Sha256":"{0}"}}' -f (Get-FileHash -LiteralPath $graphZip -Algorithm SHA256).Hash))
    }
}

function New-Package {
    # A release package folder, and the zip staged in the install as the monitor would hand it over.
    param([string]$Scenario, [string]$Install, [switch]$SilentMonitor, [switch]$FailEnable, [switch]$MultiLibrary, [string]$Version = '9.9.9')
    $dir = Join-Path $Scenario 'package'
    New-ProgramSet -Dir $dir -Version $Version -SilentMonitor:$SilentMonitor -FailEnable:$FailEnable -MultiLibraryPackage:$MultiLibrary
    $stage = Join-Path $Install ('.OneDriveSyncMonitor-update-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    $zip = Join-Path $stage 'release.zip'
    [IO.Compression.ZipFile]::CreateFromDirectory($dir, $zip)
    [pscustomobject]@{ Dir = $dir; Zip = $zip; Sha256 = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant(); Version = $Version }
}

function Wait-Until([scriptblock]$Condition, [int]$Seconds, [string]$Message) {
    $deadline = [DateTime]::UtcNow.AddSeconds($Seconds)
    while (-not (& $Condition)) {
        if ([DateTime]::UtcNow -ge $deadline) { throw "Timed out: $Message" }
        Start-Sleep -Milliseconds 200
    }
}

function Get-ScriptProcesses([string]$ScriptPath) { @(Get-OwnedScriptProcesses -ScriptPath $ScriptPath) }

function Get-MonitorLog([string]$Install, [long]$Offset = 0) { Read-OneDriveMonitorLog -Path (Join-Path $Install 'monitor.log') -Offset $Offset }

function Get-LogLength([string]$Install) {
    $log = Join-Path $Install 'monitor.log'
    if (Test-Path -LiteralPath $log) { (Get-Item -LiteralPath $log).Length } else { 0 }
}

function Get-ProgramHashes([string]$Dir) {
    $hashes = [ordered]@{}
    foreach ($name in Get-OneDriveMonitorProgramFiles) {
        $path = Join-Path $Dir $name
        $hashes[$name] = if (Test-Path -LiteralPath $path) { (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash } else { $null }
    }
    $hashes
}

function Assert-SameHashes($Expected, $Actual, [string]$What) {
    $different = @($Expected.Keys | Where-Object { $Expected[$_] -ne $Actual[$_] })
    Assert (-not $different.Count) "$What differ: $($different -join ', ')"
}

function Get-RunText { (@($global:FakeRun.Keys | Sort-Object | ForEach-Object { "$_=$($global:FakeRun[$_])" })) -join "`n" }

function New-OldInstall {
    # Version 9.9.8, running: monitor from its task, tray, and sync as asked. Returns what it looked like.
    param([string]$Scenario, [switch]$Supervisor, [switch]$Backup, [switch]$MultiLibrary, [string]$SupervisorStop, [string]$UpdaterText,
        # Task Scheduler refused, as on some servers: the monitor runs from its startup entry.
        [switch]$NoTask, [string]$Version = '9.9.8')
    $install = Join-Path $Scenario $(if ($global:InstallName) { $global:InstallName } else { 'install' })
    New-ProgramSet -Dir $install -Version $Version -UpdaterText $UpdaterText
    [IO.File]::WriteAllText((Join-Path $install 'config.json'),
        '{"Repository":"test/test","AutoUpdateEnabled":true,"ForcedSyncTime":"05:00","UpdateTime":"04:15","UpdateCheckHours":24}')
    [IO.File]::WriteAllText((Join-Path $install 'state.json'), '{"Data":"kept"}')
    [IO.File]::WriteAllText((Join-Path $install 'update.request'), 'requested by test')
    [IO.File]::WriteAllText((Join-Path $install 'update-status.json'),
        '{"AttemptUtc":"2026-12-10T04:15:00.0000000Z","TargetVersion":"9.9.9","Trigger":"Scheduled","Result":"Started"}')
    New-Item -ItemType Directory -Path (Join-Path $install 'recovery\lib') -Force | Out-Null
    if ($MultiLibrary -or $Supervisor -or $SupervisorStop) {
        New-Item -ItemType Directory -Path (Join-Path $install 'libraries') -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $install 'libraries\status.json'), '{}')
    }
    if ($SupervisorStop) { [IO.File]::WriteAllText((Join-Path $install 'libraries\supervisor.stop'), $SupervisorStop) }
    $monitor = Join-Path $install 'OneDriveSyncMonitor.ps1'
    $arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -ConfigPath "{1}"' -f $monitor, (Join-Path $install 'config.json')
    if ($NoTask) {
        $xml = $null
        $global:OdsmDenyTasks = $true
        $arguments += ' -IntervalSeconds 45'
        $global:FakeRun['OneDriveSyncMonitor'] = '"{0}" {1}' -f $powershell, $arguments
    }
    else {
        $xml = New-TaskXml -Description 'old task 9.9.8' -Arguments $arguments
        $global:FakeTask = @{ TaskName = 'OneDrive Sync Monitor'; TaskPath = '\'; Xml = $xml; Arguments = $arguments }
    }
    $global:FakeRun['OneDriveSyncMonitorTray'] = '"{0}"' -f (Join-Path $install 'OneDriveSyncMonitorTray.exe')
    foreach ($sync in @(@{ On = $Supervisor; Name = 'OneDriveMultiLibrarySync'; File = 'MultiLibrarySync.ps1' }, @{ On = $Backup; Name = 'OneDriveCloudBackup'; File = 'OneDriveCloudBackup.ps1' })) {
        if (-not $sync.On) { continue }
        $syncArguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}"' -f (Join-Path $install $sync.File)
        $global:FakeRun[$sync.Name] = '"{0}" {1}' -f $powershell, $syncArguments
        Start-Process -FilePath $powershell -ArgumentList $syncArguments -WindowStyle Hidden
    }
    if ($Backup) { [IO.File]::WriteAllText((Join-Path $install 'cloud-backup.json'), '{}') }
    if ($NoTask) { Start-Process -FilePath $powershell -ArgumentList $arguments -WindowStyle Hidden } else { Start-ScheduledTask -TaskName 'OneDrive Sync Monitor' }
    Start-Process -FilePath (Join-Path $install 'OneDriveSyncMonitorTray.exe')
    Wait-Until { (Get-MonitorLog $install) -match ('monitor started \(version=' + [regex]::Escape($Version)) } 30 'old monitor start'
    if ($Supervisor) { Wait-Until { @(Get-ChildItem -LiteralPath $install -Filter 'supervisor-*.held').Count } 30 'old supervisor start' }
    if ($Backup) { Wait-Until { @(Get-ScriptProcesses (Join-Path $install 'OneDriveCloudBackup.ps1')).Count } 30 'old backup start' }
    Wait-Until { @(Get-OwnedTrayProcesses -InstallPath $install).Count } 30 'old tray start'
    $global:OdsmCalls.Clear()
    [pscustomobject]@{ Install = $install; Hashes = (Get-ProgramHashes $install); TaskXml = $xml; RunText = (Get-RunText) }
}

function Invoke-Quiet([string]$Path, [hashtable]$Arguments) {
    if ($ShowOutput) { & $Path @Arguments } else { & $Path @Arguments 3>$null 6>$null | Out-Null }
}

function Invoke-Updater($Old, $Package, [hashtable]$Extra = @{}) {
    $arguments = @{ Repository = 'test/test'; ReleaseTag = 'v' + $Package.Version; PackagePath = $Package.Zip; ExpectedSha256 = $Package.Sha256
        InstallPath = $Old.Install; MonitorPid = 0 } + $Extra
    Invoke-Quiet -Path (Join-Path $Old.Install 'Update-OneDriveSyncMonitor.ps1') -Arguments $arguments
}

function Invoke-LegacyUpdateCheck([string]$Install) {
    # The 1.7.28 monitor's update check at its start, from its real code, against this install's
    # config.json. GitHub offers 1.8.0; returns how many installs it would start.
    $dir = Join-Path (Split-Path -Parent $Install) 'legacy-monitor'
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $dir 'OneDriveSyncMonitor.ps1'), $oldMonitor)
    [IO.File]::WriteAllText((Join-Path $dir 'version.json'), '{"version":"1.7.28"}')
    & {
        . (Join-Path $dir 'OneDriveSyncMonitor.ps1') -LoadFunctionsOnly -ConfigPath (Join-Path $Install 'config.json') `
            -LogPath (Join-Path $dir 'monitor.log') -StatePath (Join-Path $dir 'state.json') -CloudStatePath (Join-Path $dir 'cloud-backup-state.json')
        $script:legacyInstalls = 0
        function Get-GhCliPath { throw 'gh is not installed' }
        function Get-LatestReleaseInfo { [pscustomobject]@{ tag_name = 'v1.8.0'; assets = @() } }
        function Start-ReleaseUpdate { $script:legacyInstalls++; $true }
        Invoke-SelfUpdateCheck -Config (Get-MonitorConfig) | Out-Null
        $script:legacyInstalls
    }
}

function Get-Status([string]$Install) { [IO.File]::ReadAllText((Join-Path $Install 'update-status.json')) | ConvertFrom-Json }

function Assert-MonitorMadeStatus($Status) {
    Assert ($Status.AttemptUtc -eq '2026-12-10T04:15:00.0000000Z' -and $Status.TargetVersion -eq '9.9.9' -and $Status.Trigger -eq 'Scheduled') "status lost the monitor's attempt fields: $($Status | ConvertTo-Json -Compress)"
}

function Assert-OneMonitor([string]$Install, [long]$Offset, [string]$Version) {
    Start-Sleep -Seconds 4
    $monitors = @(Get-ScriptProcesses (Join-Path $Install 'OneDriveSyncMonitor.ps1'))
    $log = Get-MonitorLog $Install $Offset
    Assert ($monitors.Count -eq 1) "expected one monitor, found $($monitors.Count)"
    Assert ($log -notmatch 'second monitor refused') "a second monitor was started: $log"
    Assert ($log -match ('monitor started \(version=' + [regex]::Escape($Version) + ',')) "no monitor $Version started after the update: $log"
}

function Assert-OneSupervisor([string]$Install, [string]$When) {
    $found = @(Get-ScriptProcesses (Join-Path $Install 'MultiLibrarySync.ps1'))
    $held = @(Get-ChildItem -LiteralPath $Install -Filter 'supervisor-*.held' | ForEach-Object { $_.Name })
    Assert ($found.Count -eq 1) "expected one sync supervisor $When, found $($found.Count) ($(@($found.ProcessId) -join ', ')); started: $($held -join ', ')"
}

function Assert-OldVersionRestored($Old, [long]$Offset, [string]$Version = '9.9.8') {
    Assert-SameHashes $Old.Hashes (Get-ProgramHashes $Old.Install) 'program files after rollback'
    if ($Old.TaskXml) { Assert ($global:FakeTask -and $global:FakeTask.Xml -ceq $Old.TaskXml) 'scheduled task was not restored exactly' }
    else { Assert (-not $global:FakeTask) 'a scheduled task appeared' }
    Assert ((Get-RunText) -ceq $Old.RunText) "startup entries were not restored exactly: $(Get-RunText)"
    Assert (-not (Test-Path -LiteralPath (Join-Path $Old.Install '.previous'))) '.previous was left after a complete rollback'
    Assert (-not (Test-Path -LiteralPath (Join-Path $Old.Install 'cloud-backup.stop'))) 'cloud-backup.stop was left behind'
    Assert (-not (Test-Path -LiteralPath (Join-Path $Old.Install 'libraries\supervisor.stop'))) 'supervisor.stop was left behind'
    Assert-OneMonitor $Old.Install $Offset $Version
    Assert (@(Get-OwnedTrayProcesses -InstallPath $Old.Install).Count -eq 1) 'tray is not running after rollback'
}

function Stop-TestProcesses([string]$Under) {
    foreach ($wrapper in $global:OdsmWrappers) { if (-not $wrapper.HasExited) { try { $wrapper.Kill() } catch { } } }
    for ($i = 0; $i -lt 20; $i++) {
        $left = @(Get-CimInstance Win32_Process | Where-Object {
            $_.ProcessId -ne $PID -and ([string]$_.CommandLine + ' ' + [string]$_.ExecutablePath).IndexOf($Under, [StringComparison]::OrdinalIgnoreCase) -ge 0 })
        if (-not $left.Count) { return }
        foreach ($process in $left) { try { Microsoft.PowerShell.Management\Stop-Process -Id $process.ProcessId -Force -ErrorAction Stop } catch { } }
        Start-Sleep -Milliseconds 250
    }
}

# --- Scenarios ---------------------------------------------------------------------------

$results = [ordered]@{}
function Invoke-Scenario([string]$Name, [scriptblock]$Body) {
    if ($Only.Count -and $Name -notin $Only) { return }
    $global:FakeTask = $null; $global:FakeTaskRun = $null; $global:FakeRun = [ordered]@{}
    $global:OdsmCalls = [Collections.Generic.List[string]]::new()
    $global:OdsmStopLog = [Collections.Generic.List[object]]::new()
    $global:OdsmWrappers = [Collections.Generic.List[object]]::new()
    $global:OdsmFailStop = $null; $global:OdsmDenyTasks = $false
    $scenario = Join-Path $testRoot $Name
    New-Item -ItemType Directory -Path $scenario -Force | Out-Null
    $watch = [Diagnostics.Stopwatch]::StartNew()
    try {
        & $Body $scenario
        $results[$Name] = $true
        Write-Host ("PASS {0} ({1:N0} s)" -f $Name, $watch.Elapsed.TotalSeconds)
    }
    catch {
        $results[$Name] = $false
        Write-Host ("FAIL {0} ({1:N0} s): {2} [line {3}]" -f $Name, $watch.Elapsed.TotalSeconds, $_.Exception.Message, $_.InvocationInfo.ScriptLineNumber)
        if ($ShowOutput) {
            Write-Host (Get-MonitorLog (Join-Path $scenario 'install'))
            Get-ChildItem -LiteralPath (Join-Path $scenario 'install') -Force -ErrorAction SilentlyContinue | Where-Object Name -match 'supervisor|enable|\.stop$|^\.' | ForEach-Object { Write-Host "$($_.Name) $($_.LastWriteTimeUtc.ToString('o'))" }
            Write-Host "calls: $($global:OdsmCalls -join ', ')"
            Write-Host "run: $(Get-RunText)"
        }
    }
    finally {
        $global:OdsmFailStop = $null
        Stop-TestProcesses -Under $scenario
    }
}

# --- Audit 2 lifecycle: helpers ----------------------------------------------------------

$global:ProbeResults = [Collections.Generic.List[object]]::new()
$global:ProbeInstall = $null
$global:InstallName = $null
$updater180 = (& git -C $GitRoot show ('{0}:Update-OneDriveSyncMonitor.ps1' -f $Updater180Commit)) -join "`r`n"
Assert ($LASTEXITCODE -eq 0 -and $updater180 -match 'OperationCanceledException') "Cannot read the $Updater180Commit updater from $GitRoot"

# Holds the install lock from another process, as a second installer would.
$holderPath = Join-Path $testRoot 'lock-holder.ps1'
[IO.File]::WriteAllText($holderPath, @'
param([string]$Name, [int]$Seconds, [string]$ResultFile)
$mutex = [Threading.Mutex]::new($false, $Name)
$held = $false
try { $held = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $held = $true }
[IO.File]::WriteAllText($ResultFile + '.tmp', $(if ($held) { 'acquired' } else { 'refused' }))
[IO.File]::Move($ResultFile + '.tmp', $ResultFile)
if ($held) { Start-Sleep -Seconds $Seconds; $mutex.ReleaseMutex() }
'@)

function Start-LockHolder([int]$Seconds) {
    $result = Join-Path $testRoot ('lock-' + [guid]::NewGuid().ToString('N') + '.txt')
    $process = Start-Process -FilePath $powershell -PassThru -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Name {1} -Seconds {2} -ResultFile "{3}"' -f $holderPath, $installLockName, $Seconds, $result)
    Wait-Until { Test-Path -LiteralPath $result } 30 'lock holder start'
    [pscustomobject]@{ Process = $process; State = [IO.File]::ReadAllText($result) }
}

function Test-InstallLockFree { $probe = Start-LockHolder 0; [void]$probe.Process.WaitForExit(10000); $probe.State -eq 'acquired' }

# A webhook receiver on 127.0.0.1 only. Respond: answers 200. Hang: reads the request and never answers.
$stubPath = Join-Path $testRoot 'webhook-stub.ps1'
[IO.File]::WriteAllText($stubPath, (@'
param([string]$PortFile, [string]$RequestDir, [string]$Mode = 'Respond')
$listener = [Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, 0)
$listener.Start()
[IO.File]::WriteAllText($PortFile + '.tmp', [string]$listener.LocalEndpoint.Port)
[IO.File]::Move($PortFile + '.tmp', $PortFile)
$held = New-Object System.Collections.ArrayList
$count = 0
$deadline = [DateTime]::UtcNow.AddMinutes(10)
while ([DateTime]::UtcNow -lt $deadline -and (Get-Process -Id __TESTPID__ -ErrorAction SilentlyContinue)) {
    if (-not $listener.Pending()) { Start-Sleep -Milliseconds 50; continue }
    $client = $listener.AcceptTcpClient()
    $client.ReceiveTimeout = 5000
    $stream = $client.GetStream()
    $head = New-Object System.Text.StringBuilder
    while (-not $head.ToString().EndsWith("`r`n`r`n")) { $byte = $stream.ReadByte(); if ($byte -lt 0) { break }; [void]$head.Append([char]$byte) }
    $length = 0
    $match = [regex]::Match($head.ToString(), '(?im)^Content-Length:\s*(\d+)')
    if ($match.Success) { $length = [int]$match.Groups[1].Value }
    if ($head.ToString() -match '(?im)^Expect:\s*100-continue') { $continue = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 100 Continue`r`n`r`n"); $stream.Write($continue, 0, $continue.Length) }
    $body = New-Object byte[] $length
    $read = 0
    while ($read -lt $length) { $part = $stream.Read($body, $read, $length - $read); if ($part -le 0) { break }; $read += $part }
    $count++
    $file = Join-Path $RequestDir ('request-{0}.txt' -f $count)
    [IO.File]::WriteAllText($file + '.tmp', $head.ToString() + [Text.Encoding]::UTF8.GetString($body, 0, $read))
    [IO.File]::Move($file + '.tmp', $file)
    if ($Mode -eq 'Hang') { [void]$held.Add($client); continue }
    $ok = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 200 OK`r`nContent-Length: 0`r`nConnection: close`r`n`r`n")
    $stream.Write($ok, 0, $ok.Length)
    $stream.Flush()
    $client.Close()
}
'@).Replace('__TESTPID__', [string]$PID))

function Start-WebhookStub([string]$Dir, [string]$Mode = 'Respond') {
    New-Item -ItemType Directory -Path $Dir -Force | Out-Null
    $portFile = Join-Path $Dir 'port.txt'
    $process = Start-Process -FilePath $powershell -PassThru -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -PortFile "{1}" -RequestDir "{2}" -Mode {3}' -f $stubPath, $portFile, $Dir, $Mode)
    Wait-Until { Test-Path -LiteralPath $portFile } 30 'webhook stub start'
    [pscustomobject]@{ Url = ('http://127.0.0.1:{0}/hook' -f [IO.File]::ReadAllText($portFile).Trim()); Dir = $Dir; Process = $process }
}

function Get-StubRequests($Stub) { @(Get-ChildItem -LiteralPath $Stub.Dir -Filter 'request-*.txt' | Sort-Object Name | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) }

# A 1.7.28 config.json; the webhook, when given, is the local stub, protected for this user as the installer stores it.
function Set-LegacyConfig([string]$Install, [string]$WebhookUrl = '', [hashtable]$Change = @{}) {
    $config = [ordered]@{}
    foreach ($key in $legacyConfig.Keys) { $config[$key] = $legacyConfig[$key] }
    if ($WebhookUrl) { $config['WebhookUrlProtected'] = ConvertTo-SecureString $WebhookUrl -AsPlainText -Force | ConvertFrom-SecureString }
    foreach ($key in $Change.Keys) { $config[$key] = $Change[$key] }
    [IO.File]::WriteAllText((Join-Path $Install 'config.json'), ($config | ConvertTo-Json))
}

function Get-Config([string]$Install) { [IO.File]::ReadAllText((Join-Path $Install 'config.json')) | ConvertFrom-Json }

function New-PackageX {
    # New-Package with a chosen version and changes to the package files before it is zipped.
    param([string]$Scenario, [string]$Install, [switch]$FailEnable, [switch]$MultiLibrary, [string]$Version = '1.8.0', [switch]$RealMonitor, [switch]$NoMapping)
    $dir = Join-Path $Scenario 'package'
    New-ProgramSet -Dir $dir -Version $Version -FailEnable:$FailEnable -MultiLibraryPackage:$MultiLibrary
    # The release's own alert code; only ever loaded, never started as a monitor, by these scenarios.
    if ($RealMonitor) { Copy-Item -LiteralPath (Join-Path $SourceRoot 'OneDriveSyncMonitor.ps1') -Destination $dir -Force }
    # Discovery finds no verified mapping at this moment (OneDrive restarting, signed out, drive offline).
    if ($NoMapping) {
        $path = Join-Path $dir 'MultiLibrarySync.ps1'
        [IO.File]::WriteAllText($path, [IO.File]::ReadAllText($path).Replace("Status = 'Discovered'", "Status = 'Unavailable'"))
    }
    $stage = Join-Path $Install ('.OneDriveSyncMonitor-update-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    $zip = Join-Path $stage 'release.zip'
    [IO.Compression.ZipFile]::CreateFromDirectory($dir, $zip)
    [pscustomobject]@{ Dir = $dir; Zip = $zip; Sha256 = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant(); Version = $Version }
}

function Assert-NothingChanged($Old, [string]$When) {
    Assert ($global:OdsmStopLog.Count -eq 0 -and -not ($global:OdsmCalls -match 'task|run-')) "$When stopped or changed something: $($global:OdsmCalls -join ', ')"
    Assert-SameHashes $Old.Hashes (Get-ProgramHashes $Old.Install) "program files $When"
    Assert (-not (Test-Path -LiteralPath (Join-Path $Old.Install '.previous'))) ".previous was made $When"
}

# --- Audit 2 lifecycle: scenarios --------------------------------------------------------

$realLocalAppData = $env:LOCALAPPDATA
try {
    # L2: a second installer, by hand or from the 1.8.0 updater that installs 1.8.1, is refused while one runs.
    Invoke-Scenario 'L2-second-installer-refused' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -MultiLibrary -UpdaterText $updater180
        $holder = Start-LockHolder 600
        try {
            Assert ($holder.State -eq 'acquired') 'the test could not take the install lock'
            $package = New-PackageX -Scenario $scenario -Install $old.Install -MultiLibrary -Version '9.9.9'
            foreach ($script in @('Install-OneDriveSyncMonitor.ps1', 'Setup-MultiLibrarySync.ps1')) {
                $refused = $null
                try { Invoke-Quiet -Path (Join-Path $package.Dir $script) -Arguments @{ InstallPath = $old.Install } } catch { $refused = $_ }
                Assert ($refused -and $refused.Exception -is [OperationCanceledException] -and $refused.Exception.Message -match 'Another OneDrive Sync Monitor install, repair or rollback is running') "$script by hand was not refused: $refused"
            }
            Assert-NothingChanged $old 'by a refused install'
            $offset = Get-LogLength $old.Install
            Invoke-Updater $old $package @{ PackageVariant = 'MultiLibrary' }
            $status = Get-Status $old.Install
            Assert ($status.Result -eq 'Deferred' -and $status.Detail -match 'Another OneDrive Sync Monitor install') "1.8.0 updater status: $($status | ConvertTo-Json -Compress)"
            Assert ((Get-MonitorLog $old.Install $offset) -match 'updater: Deferred \(test/test release v9\.9\.9\): Another OneDrive Sync Monitor install') "1.8.0 updater did not log the refusal: $(Get-MonitorLog $old.Install $offset)"
            Assert-NothingChanged $old 'by the refused update'
        }
        finally { if (-not $holder.Process.HasExited) { $holder.Process.Kill() } }
    }

    # L2: the 1.7.28 updater sees the refusal as a failed update; nothing changes, and a refusal is not a failure of the release.
    Invoke-Scenario 'L2-legacy-updater-refused' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater -Version '1.7.28'
        Set-LegacyConfig $old.Install
        $holder = Start-LockHolder 600
        try {
            $package = New-PackageX -Scenario $scenario -Install $old.Install -Version '1.8.0'
            $offset = Get-LogLength $old.Install
            Invoke-Updater $old $package @{ PowerShellPath = $powershell }
            $log = Get-MonitorLog $old.Install $offset
            Assert ($log -match 'updater: update failed: Another OneDrive Sync Monitor install') "1.7.28 updater did not log the refusal: $log"
            Assert-NothingChanged $old 'by the refused legacy update'
            $config = Get-Config $old.Install
            Assert ($config.AutoUpdateEnabled -eq $true -and -not $config.AutoUpdateOffReason) "a refused install changed automatic updates: $($config | ConvertTo-Json -Compress)"
        }
        finally { if (-not $holder.Process.HasExited) { $holder.Process.Kill() } }
    }

    # L2: the current updater, refused, waits for the running install before it starts the monitor; then
    # the same update installs, and the lock (updater, setup and installer on one thread) is free afterwards.
    Invoke-Scenario 'L2-updater-waits-then-installs' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -MultiLibrary
        # The monitor handed over to the updater and exited, as before every update.
        Stop-ScheduledTask -TaskName 'OneDrive Sync Monitor'
        Wait-Until { -not @(Get-ScriptProcesses (Join-Path $old.Install 'OneDriveSyncMonitor.ps1')).Count } 30 'monitor exit'
        $package = New-PackageX -Scenario $scenario -Install $old.Install -MultiLibrary -Version '9.9.9'
        $holder = Start-LockHolder 6
        $offset = Get-LogLength $old.Install
        $watch = [Diagnostics.Stopwatch]::StartNew()
        Invoke-Updater $old $package @{ PackageVariant = 'MultiLibrary' }
        $elapsed = $watch.Elapsed.TotalSeconds
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Deferred' -and $status.Detail -match 'Another OneDrive Sync Monitor install') "status: $($status | ConvertTo-Json -Compress)"
        Assert ($elapsed -ge 4) "the updater did not wait for the running install before starting the monitor ($elapsed s)"
        Assert-SameHashes $old.Hashes (Get-ProgramHashes $old.Install) 'program files after a refused update'
        Assert-OneMonitor $old.Install $offset '9.9.8'
        $retry = New-PackageX -Scenario (Join-Path $scenario 'retry') -Install $old.Install -MultiLibrary -Version '9.9.9'
        Invoke-Updater $old $retry @{ PackageVariant = 'MultiLibrary' }
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Updated') "retry status: $($status | ConvertTo-Json -Compress)"
        Assert (Test-InstallLockFree) 'the install lock was still held after the update'
    }

    # L2: a crash left a 1.7.28 -> 1.8.0 update at Copying. The repair restarts the 1.7.28 monitor; it must
    # not find automatic updates on, or it starts this update again beside the running install.
    Invoke-Scenario 'L2-legacy-repair-switches-updates-off-first' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater -Version '1.7.28'
        Set-LegacyConfig $old.Install
        $package = New-PackageX -Scenario $scenario -Install $old.Install -Version '1.8.0'
        $journal = Backup-OneDriveMonitorProgram -InstallPath $old.Install
        $journal.Instances = Get-OneDriveMonitorInstances -InstallPath $old.Install
        $journal.Phase = 'Copying'
        Save-OneDriveMonitorJournal -InstallPath $old.Install -Journal $journal
        [IO.File]::WriteAllText((Join-Path $old.Install 'libraries\supervisor.stop'), 'interactive 999999 2026-12-10T04:15:01.0000000Z')
        Stop-TestProcesses -Under $old.Install
        $global:FakeTaskRun = $null
        $offset = Get-LogLength $old.Install
        $global:ProbeResults.Clear(); $global:ProbeInstall = $old.Install
        try { Invoke-Updater $old $package @{ PowerShellPath = $powershell } }
        finally { $global:ProbeInstall = $null }
        $first = $global:ProbeResults | Select-Object -First 1
        Assert ($first -and $first.Version -match '1\.7\.28') "the repair did not restart the 1.7.28 monitor first: $($global:ProbeResults | ConvertTo-Json -Compress)"
        Assert ($first.Auto -eq $false -and $first.Legacy -eq 0) "the repair restarted the 1.7.28 monitor with automatic updates on (it would start $($first.Legacy) install(s))"
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'updated from test/test release v1\.8\.0') "the install after the repair did not finish: $log"
        Assert-OneMonitor $old.Install $offset '1.8.0'
        $config = Get-Config $old.Install
        Assert ($config.AutoUpdateEnabled -eq $true -and -not $config.AutoUpdateOffReason) "the successful install left automatic updates off: $($config | ConvertTo-Json -Compress)"
    }

    # L3 (+L1): the server's path. The 1.7.28 updater runs the MultiLibrary setup, which fails before its
    # backup. Updates go off with the reason and a person is told once; run by hand, nothing changes.
    Invoke-Scenario 'L3-legacy-prebackup-failure-stops-retry' {
        param($scenario)
        # The 1.7.28 updater runs Setup-MultiLibrarySync.ps1 with no -InstallPath: the install is LOCALAPPDATA\OneDriveSyncMonitor.
        $env:LOCALAPPDATA = $scenario; $global:InstallName = 'OneDriveSyncMonitor'
        $stub = Start-WebhookStub (Join-Path $scenario 'webhook')
        try {
            $old = New-OldInstall -Scenario $scenario -Supervisor -MultiLibrary -UpdaterText $oldUpdater -Version '1.7.28'
            Set-LegacyConfig $old.Install -WebhookUrl $stub.Url
            $package = New-PackageX -Scenario $scenario -Install $old.Install -MultiLibrary -NoMapping -RealMonitor
            $offset = Get-LogLength $old.Install
            Invoke-Updater $old $package @{ PowerShellPath = $powershell; PackageVariant = 'MultiLibrary' }
            $log = Get-MonitorLog $old.Install $offset
            Assert ($log -match 'updater: update failed: No safe, verified local library mapping') "1.7.28 updater did not see the failure: $log"
            $config = Get-Config $old.Install
            Assert ($config.AutoUpdateEnabled -eq $false -and $config.AutoUpdateOffReason -match 'the update to 1\.8\.0 failed: No safe, verified local library mapping') "automatic updates stayed on: $($config | ConvertTo-Json -Compress)"
            Assert ((Invoke-LegacyUpdateCheck $old.Install) -eq 0) 'the 1.7.28 monitor would start the failing update again at its next start'
            Assert ($log -match 'automatic updates turned off') "reason not logged: $log"
            Assert-NothingChanged $old 'by a failure before the backup'
            $requests = @(Get-StubRequests $stub)
            Assert ($requests.Count -eq 1) "expected one alert, the webhook got $($requests.Count)"
            Assert ($requests[0] -match 'update to 1\.8\.0 failed' -and $requests[0] -match '1\.7\.28 still runs' -and $requests[0] -match 'Automatic updates are now off' -and $requests[0] -match 'No safe, verified local library mapping') "alert text: $($requests[0])"
            # A person running the same setup by hand sees the error; automatic updates and the webhook are left alone.
            Set-LegacyConfig $old.Install -WebhookUrl $stub.Url
            $failed = $null
            try { Invoke-Quiet -Path (Join-Path $package.Dir 'Setup-MultiLibrarySync.ps1') -Arguments @{ InstallPath = $old.Install } } catch { $failed = $_.Exception.Message }
            Assert ($failed -match 'No safe, verified local library mapping') "hand-run setup did not fail as staged: $failed"
            $config = Get-Config $old.Install
            Assert ($config.AutoUpdateEnabled -eq $true -and -not $config.AutoUpdateOffReason) "a hand-run setup turned automatic updates off: $($config | ConvertTo-Json -Compress)"
            Assert (@(Get-StubRequests $stub).Count -eq 1) 'a hand-run setup sent an alert'
        }
        finally { $env:LOCALAPPDATA = $realLocalAppData; $global:InstallName = $null }
    }

    # L3 (+L1): the installer itself fails before its backup (a program file is open elsewhere), run by the 1.7.28 updater.
    Invoke-Scenario 'L3-legacy-installer-prebackup-failure-stops-retry' {
        param($scenario)
        $stub = Start-WebhookStub (Join-Path $scenario 'webhook')
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater -Version '1.7.28'
        Set-LegacyConfig $old.Install -WebhookUrl $stub.Url
        $package = New-PackageX -Scenario $scenario -Install $old.Install -Version '1.8.0' -RealMonitor
        $offset = Get-LogLength $old.Install
        $lock = [IO.File]::Open((Join-Path $old.Install 'OneClick-Uninstall.cmd'), 'Open', 'Read', 'None')
        try { Invoke-Updater $old $package @{ PowerShellPath = $powershell } }
        finally { $lock.Dispose() }
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'updater: update failed: .*being used by another process') "the backup did not fail as staged: $log"
        Assert ($global:OdsmStopLog.Count -eq 0 -and -not ($global:OdsmCalls -match 'task|run-')) "a failure before the backup stopped or changed something: $($global:OdsmCalls -join ', ')"
        Assert-SameHashes $old.Hashes (Get-ProgramHashes $old.Install) 'program files after a failure before the backup'
        $config = Get-Config $old.Install
        Assert ($config.AutoUpdateEnabled -eq $false -and $config.AutoUpdateOffReason -match 'the update to 1\.8\.0 failed: .*being used by another process') "automatic updates stayed on: $($config | ConvertTo-Json -Compress)"
        Assert ((Invoke-LegacyUpdateCheck $old.Install) -eq 0) 'the 1.7.28 monitor would start the failing update again at its next start'
        $requests = @(Get-StubRequests $stub)
        Assert ($requests.Count -eq 1 -and $requests[0] -match '1\.7\.28 still runs' -and $requests[0] -match 'Automatic updates are now off') "alerts: $($requests -join ' || ')"
    }

    # L4: MultiLibrary. A failed update turned automatic updates off with a reason; the retry that works turns them back on.
    Invoke-Scenario 'L4-multilibrary-retry-turns-updates-back-on' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -MultiLibrary -Version '1.7.28'
        Set-LegacyConfig $old.Install -Change @{ AutoUpdateEnabled = $false; AutoUpdateOffReason = '2026-12-11 04:16:00Z the update to 1.8.0 failed: stub' }
        $package = New-PackageX -Scenario $scenario -Install $old.Install -MultiLibrary -Version '1.8.0'
        & {
            . (Join-Path $package.Dir 'Setup-MultiLibrarySync.ps1') -LoadFunctionsOnly
            Assert ((Get-MultiLibraryDisableAutoUpdate -InstallPath $old.Install) -eq $false) 'updates turned off by a failed update are not turned back on by the retry'
        }
        Invoke-Quiet -Path (Join-Path $package.Dir 'Setup-MultiLibrarySync.ps1') -Arguments @{ InstallPath = $old.Install }
        $config = Get-Config $old.Install
        Assert ([IO.File]::ReadAllText((Join-Path $old.Install 'version.json')) -match '1\.8\.0') 'the retry did not install'
        Assert ($config.AutoUpdateEnabled -eq $true -and -not $config.AutoUpdateOffReason) "the successful MultiLibrary retry left automatic updates off: $($config | ConvertTo-Json -Compress)"
        # Turned off by a person (no reason): stays off.
        Set-LegacyConfig $old.Install -Change @{ AutoUpdateEnabled = $false }
        $again = New-PackageX -Scenario (Join-Path $scenario 'again') -Install $old.Install -MultiLibrary -Version '1.8.0'
        Invoke-Quiet -Path (Join-Path $again.Dir 'Setup-MultiLibrarySync.ps1') -Arguments @{ InstallPath = $old.Install }
        $config = Get-Config $old.Install
        Assert ($config.AutoUpdateEnabled -eq $false) "automatic updates a person turned off were turned on: $($config | ConvertTo-Json -Compress)"
    }

    # L1: the 1.7.28 updater's install fails after the backup and rolls back to 1.7.28: one alert, after the rollback.
    Invoke-Scenario 'L1-legacy-rollback-alerts-once' {
        param($scenario)
        $stub = Start-WebhookStub (Join-Path $scenario 'webhook')
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater -Version '1.7.28'
        Set-LegacyConfig $old.Install -WebhookUrl $stub.Url
        $package = New-PackageX -Scenario $scenario -Install $old.Install -Version '1.8.0' -FailEnable -RealMonitor
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package @{ PowerShellPath = $powershell }
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'update failed: stub enable failed') "1.7.28 updater did not see the failure: $log"
        Assert-OldVersionRestored $old $offset '1.7.28'
        $requests = @(Get-StubRequests $stub)
        Assert ($requests.Count -eq 1) "expected one alert, the webhook got $($requests.Count)"
        Assert ($requests[0] -match 'update to 1\.8\.0 failed' -and $requests[0] -match 'rolled back to 1\.7\.28' -and $requests[0] -match 'Automatic updates are now off' -and $requests[0] -match 'stub enable failed') "alert text: $($requests[0])"
        Assert ($log -match 'installer: update failure alert sent') "alert not logged: $log"
        Assert ($log.IndexOf('installer: install failed') -lt $log.IndexOf('installer: update failure alert sent')) "the alert was sent before the rollback finished: $log"
        # Run by hand, the person sees the failure; no alert.
        Set-LegacyConfig $old.Install -WebhookUrl $stub.Url
        $failed = $null
        try { Invoke-Quiet -Path (Join-Path $package.Dir 'Install-OneDriveSyncMonitor.ps1') -Arguments @{ InstallPath = $old.Install } } catch { $failed = $_.Exception.Message }
        Assert ($failed -match 'stub enable failed') "hand-run install did not fail as staged: $failed"
        Assert (@(Get-StubRequests $stub).Count -eq 1) 'a hand-run install sent an alert'
    }

    # L1: the alert never throws and gives up within its time limit (30 s by default).
    Invoke-Scenario 'L1-alert-never-throws-and-is-bounded' {
        param($scenario)
        $install = Join-Path $scenario 'install'
        New-Item -ItemType Directory -Path $install -Force | Out-Null
        $stub = Start-WebhookStub (Join-Path $scenario 'webhook') 'Hang'
        Set-LegacyConfig $install -WebhookUrl $stub.Url
        $alert = @{ InstallPath = $install; TargetVersion = '1.8.1'; Outcome = 'rolled back to 1.7.28'; Reason = 'stub' }
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $sent = Send-OneDriveMonitorUpdateFailureAlert -PackageRoot $SourceRoot @alert
        $elapsed = $watch.Elapsed.TotalSeconds
        Assert ($sent -eq $false -and $elapsed -lt 32) "a webhook that never answers: sent=$sent after $elapsed s"
        Assert (@(Get-StubRequests $stub).Count -eq 1) 'the alert was not attempted'
        # A package whose monitor script hangs is stopped at the time limit.
        $hanging = Join-Path $scenario 'hanging'
        New-Item -ItemType Directory -Path $hanging -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $hanging 'OneDriveSyncMonitor.ps1'), "param([switch]`$LoadFunctionsOnly, [string]`$ConfigPath, [string]`$LogPath, [string]`$StatePath, [string]`$CloudStatePath)`r`n[IO.File]::WriteAllText((Join-Path `$PSScriptRoot 'pid.txt'), [string]`$PID)`r`nStart-Sleep -Seconds 120`r`n")
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $sent = Send-OneDriveMonitorUpdateFailureAlert -PackageRoot $hanging -TimeoutSeconds 3 @alert
        $elapsed = $watch.Elapsed.TotalSeconds
        Assert ($sent -eq $false -and $elapsed -lt 10) "a hanging alert: sent=$sent after $elapsed s"
        Assert (Test-Path -LiteralPath (Join-Path $hanging 'pid.txt')) 'the hanging monitor script did not run'
        $hungPid = [int][IO.File]::ReadAllText((Join-Path $hanging 'pid.txt'))
        Wait-Until { -not (Get-Process -Id $hungPid -ErrorAction SilentlyContinue) } 10 'the hanging alert process to be stopped'
        # Nothing to run, a broken install path: false, no exception.
        Assert ((Send-OneDriveMonitorUpdateFailureAlert -PackageRoot (Join-Path $scenario 'missing') @alert) -eq $false) 'no monitor script: not false'
        Assert ((Send-OneDriveMonitorUpdateFailureAlert -PackageRoot $SourceRoot -InstallPath '' -TargetVersion '' -Outcome '' -Reason '') -eq $false) 'empty arguments: not false'
    }

    # L6: the one-file installer removes its own extraction when setup fails too, and nothing else.
    Invoke-Scenario 'L6-oneclick-cache-removed-on-failure' {
        param($scenario)
        $tokens = $null; $errors = $null
        $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $SourceRoot 'Build-CompanyInstaller.ps1'), [ref]$tokens, [ref]$errors)
        $assignment = $ast.Find({ param($node) $node -is [Management.Automation.Language.AssignmentStatementAst] -and $node.Left.Extent.Text -eq '$portableTemplate' }, $true)
        Assert $assignment 'cannot find the one-file installer template'
        $template = $assignment.Right.Expression.Value
        $payloadDir = Join-Path $scenario 'payload'
        New-Item -ItemType Directory -Path $payloadDir -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $payloadDir 'Setup-MultiLibrarySync.ps1'), "exit [int]`$env:ODSM_TEST_SETUP_EXIT`r`n")
        foreach ($name in @('Install-OneDriveSyncMonitor.ps1', 'Graph.Authentication.zip', 'GraphDependency.json')) { [IO.File]::WriteAllText((Join-Path $payloadDir $name), 'stub') }
        $zip = Join-Path $scenario 'payload.zip'
        [IO.Compression.ZipFile]::CreateFromDirectory($payloadDir, $zip)
        $chunks = @([regex]::Matches([Convert]::ToBase64String([IO.File]::ReadAllBytes($zip)), '.{1,120}') | ForEach-Object { "    '$($_.Value)'" })
        $portable = Join-Path $scenario 'portable-oneclick.ps1'
        [IO.File]::WriteAllText($portable, $template.Replace('__EXPECTED_SHA256__', (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()).
            Replace('__VERSION__', '9.9.9').Replace('__PAYLOAD_CHUNKS__', ($chunks -join "`r`n")))
        $appData = Join-Path $scenario 'la'
        $cache = Join-Path $appData 'OneDriveSyncMonitor\installer-cache'
        $other = Join-Path $cache 'v9.9.8-0123456789abcdef0123456789abcdef'
        New-Item -ItemType Directory -Path $other -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $other 'kept.txt'), 'not this run')
        [IO.File]::WriteAllText((Join-Path $appData 'OneDriveSyncMonitor\config.json'), '{}')
        foreach ($case in @(@{ Exit = '1'; Name = 'setup fails' }, @{ Exit = '0'; Name = 'setup works' })) {
            $info = [Diagnostics.ProcessStartInfo]::new($powershell, ('-NoProfile -ExecutionPolicy Bypass -File "{0}"' -f $portable))
            $info.UseShellExecute = $false; $info.CreateNoWindow = $true; $info.RedirectStandardOutput = $true; $info.RedirectStandardError = $true
            $info.EnvironmentVariables['LOCALAPPDATA'] = $appData
            $info.EnvironmentVariables['ODSM_TEST_SETUP_EXIT'] = $case.Exit
            $process = [Diagnostics.Process]::Start($info)
            $errorTask = $process.StandardError.ReadToEndAsync()
            $output = $process.StandardOutput.ReadToEnd()
            Assert ($process.WaitForExit(120000)) "$($case.Name): the one-file installer did not finish"
            $left = @(Get-ChildItem -LiteralPath $cache -Force | ForEach-Object { $_.Name })
            Assert (($process.ExitCode -ne 0) -eq ($case.Exit -ne '0')) "$($case.Name): exit code $($process.ExitCode); $output $($errorTask.Result)"
            Assert ($left.Count -eq 1 -and $left[0] -eq (Split-Path -Leaf $other)) "$($case.Name): installer-cache holds: $($left -join ', ')"
            Assert ((Test-Path -LiteralPath (Join-Path $other 'kept.txt')) -and (Test-Path -LiteralPath (Join-Path $appData 'OneDriveSyncMonitor\config.json'))) "$($case.Name): removed something that was not its own"
        }
    }
}
finally {
    $env:LOCALAPPDATA = $realLocalAppData
    Stop-TestProcesses -Under $testRoot
    foreach ($key in @('*:SupervisorWaitSeconds', '*:VerifySeconds', 'Enter-OneDriveMonitorInstallLock:Name')) { $PSDefaultParameterValues.Remove($key) }
    Remove-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}

$failed = @($results.Keys | Where-Object { -not $results[$_] })
Write-Host ("Audit2 lifecycle: {0} passed, {1} failed" -f ($results.Count - $failed.Count), $failed.Count)
if ($failed.Count -or -not $results.Count) { exit 1 }
