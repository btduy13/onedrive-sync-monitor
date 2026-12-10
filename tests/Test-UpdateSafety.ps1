param(
    [string]$SourceRoot = (Split-Path -Parent $PSScriptRoot),
    # Where `git show` finds the 1.7.28 updater; differs from SourceRoot when a scratch copy is tested.
    [string]$GitRoot = '',
    [string]$OldUpdaterCommit = 'f5511ef',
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
$testRoot = [IO.Path]::GetFullPath((Join-Path $env:LOCALAPPDATA ('Temp\OdsmUpdateSafety-' + [guid]::NewGuid().ToString('N'))))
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
    $install = Join-Path $Scenario 'install'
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

try {
    Invoke-Scenario 'healthy-update' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -MultiLibrary -Supervisor
        $package = New-Package -Scenario $scenario -Install $old.Install -MultiLibrary
        $stateHash = (Get-FileHash -LiteralPath (Join-Path $old.Install 'state.json')).Hash
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package @{ PackageVariant = 'MultiLibrary' }
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Updated' -and $status.Detail -eq 'updated from 9.9.8 to 9.9.9' -and $status.CurrentVersion -eq '9.9.9') "status: $($status | ConvertTo-Json -Compress)"
        Assert-MonitorMadeStatus $status
        Assert (-not (Test-Path -LiteralPath (Join-Path $old.Install '.previous'))) '.previous was kept after a verified update'
        Assert-SameHashes (Get-ProgramHashes $package.Dir) (Get-ProgramHashes $old.Install) 'installed files and package'
        Assert ($global:FakeTask.Xml -match 'registered by installer' -and $global:FakeTask.Arguments -match '-IntervalSeconds 60') 'task was not re-registered'
        Assert ($global:FakeRun.Contains('OneDriveMultiLibrarySync') -and $global:FakeRun.Contains('OneDriveSyncMonitorTray') -and -not $global:FakeRun.Contains('OneDriveSyncMonitor')) "startup entries: $(Get-RunText)"
        Assert-OneSupervisor $old.Install 'after the update'
        Assert (-not (Test-Path -LiteralPath (Join-Path $old.Install 'libraries\supervisor.stop'))) 'supervisor.stop left after the update'
        Assert (@(Get-OwnedTrayProcesses -InstallPath $old.Install).Count -eq 1) 'tray is not running after the update'
        $config = [IO.File]::ReadAllText((Join-Path $old.Install 'config.json')) | ConvertFrom-Json
        Assert ($null -eq $config.UpdateCheckHours -and $config.ForcedSyncTime -eq '05:00' -and $config.UpdateTime -eq '04:15') "config: $($config | ConvertTo-Json -Compress)"
        Assert ([IO.File]::ReadAllText((Join-Path $old.Install 'update.request')) -eq 'requested by test') 'update.request changed'
        Assert ((Get-FileHash -LiteralPath (Join-Path $old.Install 'state.json')).Hash -eq $stateHash) 'state.json changed'
        Assert-OneMonitor $old.Install $offset '9.9.9'
    }

    Invoke-Scenario 'silent-new-version-rolled-back' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor
        $package = New-Package -Scenario $scenario -Install $old.Install -SilentMonitor
        $offset = Get-LogLength $old.Install
        $watch = [Diagnostics.Stopwatch]::StartNew()
        Invoke-Updater $old $package @{ VerifySeconds = 6 }
        $elapsed = $watch.Elapsed.TotalSeconds
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Failed' -and $status.Detail -match 'did not log its start within 6 s; rolled back to 9\.9\.8' -and $status.CurrentVersion -eq '9.9.8') "status: $($status | ConvertTo-Json -Compress)"
        Assert-MonitorMadeStatus $status
        Assert ($elapsed -lt 60) "rollback took $elapsed s"
        Assert-OneSupervisor $old.Install 'after rollback'
        Assert-OldVersionRestored $old $offset
    }

    Invoke-Scenario 'startup-entry-monitor-rolled-back' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -NoTask
        $package = New-Package -Scenario $scenario -Install $old.Install -SilentMonitor
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package @{ VerifySeconds = 6 }
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Failed' -and $status.Detail -match 'rolled back to 9\.9\.8$') "status: $($status | ConvertTo-Json -Compress)"
        Assert ($global:OdsmCalls -contains 'run-set:OneDriveSyncMonitor') 'the install did not fall back to the startup entry'
        Assert-OldVersionRestored $old $offset
        $commandLine = [string]@(Get-ScriptProcesses (Join-Path $old.Install 'OneDriveSyncMonitor.ps1'))[0].CommandLine
        Assert ($commandLine -match '-IntervalSeconds 45\s*$') "monitor was not restarted with its recorded command line: $commandLine"
    }

    Invoke-Scenario 'failed-install-one-monitor' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor
        $package = New-Package -Scenario $scenario -Install $old.Install -FailEnable
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Failed' -and $status.Detail -match '^install failed: stub enable failed; rolled back to 9\.9\.8$') "status: $($status | ConvertTo-Json -Compress)"
        Assert-OneSupervisor $old.Install 'after rollback'
        Assert-OldVersionRestored $old $offset
        # Only a rollback to a version before 1.8.0 turns automatic updates off.
        $config = [IO.File]::ReadAllText((Join-Path $old.Install 'config.json')) | ConvertFrom-Json
        Assert ($config.AutoUpdateEnabled -eq $true -and -not $config.AutoUpdateOffReason) "a failed update from 9.9.8 changed automatic updates: $($config | ConvertTo-Json -Compress)"
    }

    Invoke-Scenario 'old-updater-failed-install-one-monitor' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater
        $package = New-Package -Scenario $scenario -Install $old.Install -FailEnable
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package @{ PowerShellPath = $powershell }
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'update failed: stub enable failed') "1.7.28 updater did not see the failure: $log"
        Assert-OldVersionRestored $old $offset
    }

    Invoke-Scenario 'old-updater-silent-version-rolled-back' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -UpdaterText $oldUpdater
        $package = New-Package -Scenario $scenario -Install $old.Install -SilentMonitor
        $offset = Get-LogLength $old.Install
        $PSDefaultParameterValues['*:VerifySeconds'] = 6
        try { Invoke-Updater $old $package @{ PowerShellPath = $powershell } } finally { $PSDefaultParameterValues['*:VerifySeconds'] = 30 }
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'install failed: The new monitor did not log its start \(version=9\.9\.9\) within 6 s\.; previous version, monitor and sync restored') "installer did not roll back on its own: $log"
        Assert-OldVersionRestored $old $offset
    }

    Invoke-Scenario 'partial-stop-failure-restored' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -Backup
        $package = New-Package -Scenario $scenario -Install $old.Install
        $offset = Get-LogLength $old.Install
        # The tray is stopped last, so everything else is already down when this fails.
        $global:OdsmFailStop = '*OneDriveSyncMonitorTray.exe*'
        $failed = $null
        try { Invoke-Quiet -Path (Join-Path $package.Dir 'Install-OneDriveSyncMonitor.ps1') -Arguments @{ InstallPath = $old.Install } } catch { $failed = $_.Exception.Message }
        $global:OdsmFailStop = $null
        Assert ($failed -match 'could not be stopped') "installer did not fail as staged: $failed"
        Assert ($global:OdsmCalls -contains 'stop-task' -and @($global:OdsmStopLog | Where-Object Text -like '*Tray.exe*').Count) 'the stop did not get as far as the tray'
        Assert-OneSupervisor $old.Install 'after restore'
        Assert (@(Get-ScriptProcesses (Join-Path $old.Install 'OneDriveCloudBackup.ps1')).Count -eq 1) 'backup watcher is not running after restore'
        Assert ((Get-MonitorLog $old.Install $offset) -match 'install failed: simulated: .*; previous version, monitor and sync restored') 'restore not logged'
        Assert-OldVersionRestored $old $offset
    }

    Invoke-Scenario 'copy-failure-rolled-back' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor
        $package = New-Package -Scenario $scenario -Install $old.Install
        $offset = Get-LogLength $old.Install
        $lock = [IO.File]::Open((Join-Path $package.Dir 'OneClick-Uninstall.cmd'), 'Open', 'Read', 'None')
        $failed = $null
        try { Invoke-Quiet -Path (Join-Path $package.Dir 'Install-OneDriveSyncMonitor.ps1') -Arguments @{ InstallPath = $old.Install } }
        catch { $failed = $_.Exception.Message }
        finally { $lock.Dispose() }
        Assert ($failed -match 'being used by another process') "copy did not fail as staged: $failed"
        Assert-OneSupervisor $old.Install 'after rollback'
        Assert-OldVersionRestored $old $offset
    }

    Invoke-Scenario 'supervisor-wait-before-kill' {
        param($scenario)
        $install = Join-Path $scenario 'install'
        New-ProgramSet -Dir $install -Version '9.9.8'
        New-Item -ItemType Directory -Path (Join-Path $install 'libraries') -Force | Out-Null
        $supervisor = Join-Path $install 'MultiLibrarySync.ps1'
        $mutexName = 'Local\OdsmTestWait-' + [guid]::NewGuid().ToString('N')
        foreach ($case in @(@{ Mode = 'Release'; Wait = 30 }, @{ Mode = 'Hold'; Wait = 4 })) {
            Remove-Item -LiteralPath (Join-Path $install 'libraries\supervisor.stop') -Force -ErrorAction SilentlyContinue
            $global:OdsmStopLog.Clear()
            $process = Start-Process -FilePath $powershell -PassThru -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Mode {1} -MutexName {2} -HoldSeconds 3' -f $supervisor, $case.Mode, $mutexName)
            $monitorProcess = Start-Process -FilePath $powershell -PassThru -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}"' -f (Join-Path $install 'OneDriveSyncMonitor.ps1'))
            Wait-Until { Test-Path -LiteralPath (Join-Path $install "supervisor-$($process.Id).held") } 30 "$($case.Mode) supervisor holding its mutex"
            Wait-Until { @(Get-ScriptProcesses (Join-Path $install 'OneDriveSyncMonitor.ps1')).Count } 30 'monitor start'
            $started = [DateTime]::UtcNow
            Stop-OneDriveMonitorProcesses -InstallPath $install -SupervisorWaitSeconds $case.Wait -SupervisorMutexName $mutexName
            $elapsed = ([DateTime]::UtcNow - $started).TotalSeconds
            Assert ([IO.File]::ReadAllText((Join-Path $install 'libraries\supervisor.stop')) -match "^interactive $PID \d{4}-") 'stop request does not name the installer process'
            Assert ($process.WaitForExit(5000) -and $monitorProcess.WaitForExit(5000)) "$($case.Mode): processes still run"
            $firstKill = @($global:OdsmStopLog | Sort-Object Utc)[0].Utc
            $released = Join-Path $install "supervisor-$($process.Id).released"
            if ($case.Mode -eq 'Release') {
                Assert (Test-Path -LiteralPath $released) 'supervisor was killed before it released its mutex'
                $releasedUtc = [DateTime]::Parse([IO.File]::ReadAllText($released), [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
                Assert ($firstKill -gt $releasedUtc -and $elapsed -ge 2.5 -and $elapsed -lt 25) "Release: first kill $($firstKill.ToString('o')), released $($releasedUtc.ToString('o')), waited $elapsed s"
            }
            else {
                Assert (-not (Test-Path -LiteralPath $released) -and ($firstKill - $started).TotalSeconds -ge 3.9 -and $elapsed -lt 20) "Hold: first kill after $(($firstKill - $started).TotalSeconds) s, total $elapsed s"
            }
        }
    }

    Invoke-Scenario 'operator-pause-survives-update' {
        param($scenario)
        $pause = 'operator 2026-12-10T01:00:00.0000000Z'
        $old = New-OldInstall -Scenario $scenario -MultiLibrary -SupervisorStop $pause
        $package = New-Package -Scenario $scenario -Install $old.Install -MultiLibrary
        Invoke-Updater $old $package @{ PackageVariant = 'MultiLibrary' }
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Updated') "status: $($status | ConvertTo-Json -Compress)"
        $after = Read-OneDriveMonitorStopFile -Path (Join-Path $old.Install 'libraries\supervisor.stop')
        Assert ($after -ceq $pause) "operator pause was changed to: $after"
        Assert (-not $global:FakeRun.Contains('OneDriveMultiLibrarySync')) 'sync was added to startup'
        Assert (@(Get-ScriptProcesses (Join-Path $old.Install 'MultiLibrarySync.ps1')).Count -eq 0) 'sync supervisor was started'
        Assert (-not (Test-Path -LiteralPath (Join-Path $old.Install 'enable-calls.log'))) 'sync was enabled'
    }

    Invoke-Scenario 'forced-sync-defers-update' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor
        [IO.File]::WriteAllText((Join-Path $old.Install 'libraries\forced-sync.json'),
            ('{{"Status":"Running","HeartbeatUtc":"{0}"}}' -f [DateTime]::UtcNow.AddMinutes(-1).ToString('o')))
        $package = New-Package -Scenario $scenario -Install $old.Install
        $supervisorPid = @(Get-ScriptProcesses (Join-Path $old.Install 'MultiLibrarySync.ps1'))[0].ProcessId
        $monitorPid = @(Get-ScriptProcesses (Join-Path $old.Install 'OneDriveSyncMonitor.ps1'))[0].ProcessId
        Invoke-Updater $old $package
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Deferred' -and $status.Detail -match 'forced sync is running') "status: $($status | ConvertTo-Json -Compress)"
        # B5: nothing was installed, so it is no attempt for the monitor's 6-hour back-off after a failure.
        Assert ([string]::IsNullOrEmpty([string]$status.AttemptUtc) -and $status.TargetVersion -eq '9.9.9' -and $status.Trigger -eq 'Scheduled') "deferral recorded as an attempt: $($status | ConvertTo-Json -Compress)"
        Assert ($global:OdsmStopLog.Count -eq 0 -and -not ($global:OdsmCalls -match 'task|run-')) "something was stopped or changed: $($global:OdsmCalls -join ', ')"
        Assert ((Get-ProcessText $supervisorPid) -and (Get-ProcessText $monitorPid)) 'sync supervisor or monitor was stopped'
        Assert (-not (Test-Path -LiteralPath (Join-Path $old.Install 'libraries\supervisor.stop')) -and -not (Test-Path -LiteralPath (Join-Path $old.Install 'cloud-backup.stop'))) 'stop files were written'
        Assert (-not (Test-Path -LiteralPath (Join-Path $old.Install '.previous'))) '.previous was made'
        Assert-SameHashes $old.Hashes (Get-ProgramHashes $old.Install) 'program files after a deferred update'
        # A person running the installer by hand is not held back.
        Invoke-Quiet -Path (Join-Path $package.Dir 'Install-OneDriveSyncMonitor.ps1') -Arguments @{ InstallPath = $old.Install }
        Assert ([IO.File]::ReadAllText((Join-Path $old.Install 'version.json')) -match '9\.9\.9') 'hand-run install was blocked'
    }

    Invoke-Scenario 'unreadable-forced-sync-defers-update' {
        param($scenario)
        # B8: a forced-sync.json that cannot be read on any try (being replaced, or torn) may be a
        # running forced sync, so the update waits.
        $old = New-OldInstall -Scenario $scenario -Supervisor
        [IO.File]::WriteAllText((Join-Path $old.Install 'libraries\forced-sync.json'), '{"Status":"Runn')
        $package = New-Package -Scenario $scenario -Install $old.Install
        Invoke-Updater $old $package
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Deferred' -and $status.Detail -match 'cannot be read') "status: $($status | ConvertTo-Json -Compress)"
        Assert ($global:OdsmStopLog.Count -eq 0 -and -not ($global:OdsmCalls -match 'task|run-')) "something was stopped or changed: $($global:OdsmCalls -join ', ')"
        Assert-SameHashes $old.Hashes (Get-ProgramHashes $old.Install) 'program files after a deferred update'
    }

    # B10: a 1.7.28 server updates through its own monitor and updater (real 1.7.28 code from git): the
    # updater runs the new package's installer without -FromUpdater, so the installer verifies the new
    # monitor itself and rolls back on its own. The 1.7.28 monitor checks at every start and keeps no
    # record of a failed attempt.
    Invoke-Scenario 'legacy-1.7.28-update' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater -Version '1.7.28'
        [IO.File]::WriteAllText((Join-Path $old.Install 'config.json'), ($legacyConfig | ConvertTo-Json))
        $package = New-Package -Scenario $scenario -Install $old.Install -Version '1.8.0'
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package @{ PowerShellPath = $powershell }
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'updated from test/test release v1\.8\.0') "1.7.28 updater did not finish: $log"
        Assert-SameHashes (Get-ProgramHashes $package.Dir) (Get-ProgramHashes $old.Install) 'installed files and package'
        Assert-OneMonitor $old.Install $offset '1.8.0'
        Assert-OneSupervisor $old.Install 'after the update'
        $config = [IO.File]::ReadAllText((Join-Path $old.Install 'config.json')) | ConvertFrom-Json
        Assert ($config.AutoUpdateEnabled -eq $true -and $config.WebhookUrlProtected -eq $legacyConfig.WebhookUrlProtected -and $config.ComputerName -eq 'PC01' -and
            $config.NotifyItEmailEnabled -eq $false -and $config.SafeRecoveryEnabled -eq $false -and $config.StallRestartEnabled -eq $true -and
            $config.Repository -eq 'test/test' -and $null -eq $config.UpdateCheckHours) "config after the update: $($config | ConvertTo-Json -Compress)"
    }

    Invoke-Scenario 'legacy-1.7.28-failed-install-stops-retry' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor -UpdaterText $oldUpdater -Version '1.7.28'
        [IO.File]::WriteAllText((Join-Path $old.Install 'config.json'), ($legacyConfig | ConvertTo-Json))
        Assert ((Invoke-LegacyUpdateCheck $old.Install) -eq 1) 'the 1.7.28 monitor did not take the update offered.'
        $package = New-Package -Scenario $scenario -Install $old.Install -Version '1.8.0' -FailEnable
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package @{ PowerShellPath = $powershell }
        $log = Get-MonitorLog $old.Install $offset
        Assert ($log -match 'update failed: stub enable failed') "1.7.28 updater did not see the failure: $log"
        Assert-OldVersionRestored $old $offset '1.7.28'
        Assert-OneSupervisor $old.Install 'after rollback'
        # The rollback restarted the 1.7.28 monitor; its first check must not start the same install again.
        Assert ((Invoke-LegacyUpdateCheck $old.Install) -eq 0) 'the restored 1.7.28 monitor would install the failing release again at once.'
        $config = [IO.File]::ReadAllText((Join-Path $old.Install 'config.json')) | ConvertFrom-Json
        Assert ($config.AutoUpdateEnabled -eq $false -and $config.WebhookUrlProtected -eq $legacyConfig.WebhookUrlProtected -and $config.ComputerName -eq 'PC01' -and
            $config.Repository -eq 'test/test') "config after the failed update: $($config | ConvertTo-Json -Compress)"
        Assert ($log -match 'automatic updates turned off') "reason not logged: $log"
        Assert ($config.AutoUpdateOffReason -match 'stub enable failed') "reason not kept in config.json: $($config.AutoUpdateOffReason)"
        # The retry that works turns automatic updates back on.
        $retry = New-Package -Scenario ($scenario + '-retry') -Install $old.Install -Version '1.8.0'
        Invoke-Updater $old $retry @{ PowerShellPath = $powershell }
        $config = [IO.File]::ReadAllText((Join-Path $old.Install 'config.json')) | ConvertFrom-Json
        Assert ($config.AutoUpdateEnabled -eq $true -and -not $config.AutoUpdateOffReason) "a successful retry left automatic updates off: $($config | ConvertTo-Json -Compress)"
    }

    Invoke-Scenario 'crash-mid-copy-repaired' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario -Supervisor
        $package = New-Package -Scenario $scenario -Install $old.Install
        # An update that lost power while copying: stop files written, processes gone, some files new.
        $journal = Backup-OneDriveMonitorProgram -InstallPath $old.Install
        $journal.Instances = Get-OneDriveMonitorInstances -InstallPath $old.Install
        $journal.Phase = 'Copying'
        Save-OneDriveMonitorJournal -InstallPath $old.Install -Journal $journal
        [IO.File]::WriteAllText((Join-Path $old.Install 'libraries\supervisor.stop'), 'interactive 999999 2026-12-10T04:15:01.0000000Z')
        [IO.File]::WriteAllText((Join-Path $old.Install 'cloud-backup.stop'), 'disabled')
        Stop-TestProcesses -Under $old.Install
        $global:FakeTaskRun = $null
        foreach ($name in @('Manage-OneDriveSyncMonitorInstances.ps1', 'OneDriveSyncMonitor.ps1', 'Update-OneDriveSyncMonitor.ps1')) {
            Copy-Item -LiteralPath (Join-Path $package.Dir $name) -Destination (Join-Path $old.Install $name) -Force
        }
        [IO.File]::WriteAllText((Join-Path $old.Install 'Install-OneDriveSyncMonitor.ps1'), 'half-writ')
        $offset = Get-LogLength $old.Install
        Invoke-Updater $old $package
        $status = Get-Status $old.Install
        Assert ($status.Result -eq 'Updated') "status: $($status | ConvertTo-Json -Compress)"
        Assert-SameHashes (Get-ProgramHashes $package.Dir) (Get-ProgramHashes $old.Install) 'installed files and package'
        Assert (-not (Test-Path -LiteralPath (Join-Path $old.Install 'libraries\supervisor.stop')) -and -not (Test-Path -LiteralPath (Join-Path $old.Install 'cloud-backup.stop'))) 'stop files left from the crash'
        Assert-OneSupervisor $old.Install 'after the repair'
        Assert-OneMonitor $old.Install $offset '9.9.9'
    }

    Invoke-Scenario 'uninstall-keeps-recovered-files' {
        param($scenario)
        $old = New-OldInstall -Scenario $scenario
        [IO.File]::WriteAllText((Join-Path $old.Install 'recovery\lib\kept.txt'), 'only copy')
        $uninstaller = Join-Path $old.Install 'Uninstall-OneDriveSyncMonitor.ps1'
        $refused = $null
        try { Invoke-Quiet -Path $uninstaller -Arguments @{ InstallPath = $old.Install; RemoveFiles = $true } } catch { $refused = $_.Exception.Message }
        Assert ($refused -match [regex]::Escape((Join-Path $old.Install 'recovery')) -and $refused -match '1 file' -and $refused -match 'IncludeRecoveredFiles') "uninstall did not refuse: $refused"
        Assert ($global:FakeTask -and -not ($global:OdsmCalls -match 'task') -and $global:OdsmStopLog.Count -eq 0) 'uninstall stopped something before refusing'
        Assert (Test-Path -LiteralPath (Join-Path $old.Install 'recovery\lib\kept.txt')) 'recovered file is gone'
        Invoke-Quiet -Path $uninstaller -Arguments @{ InstallPath = $old.Install; RemoveFiles = $true; IncludeRecoveredFiles = $true }
        Assert (-not (Test-Path -LiteralPath $old.Install)) 'install folder was not removed'
        Assert (-not $global:FakeTask -and -not $global:FakeRun.Count) 'task or startup entries remain'
    }
}
finally {
    Stop-TestProcesses -Under $testRoot
    foreach ($key in @('*:SupervisorWaitSeconds', '*:VerifySeconds')) { $PSDefaultParameterValues.Remove($key) }
    Remove-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}

$failed = @($results.Keys | Where-Object { -not $results[$_] })
Write-Host ("Update safety: {0} passed, {1} failed" -f ($results.Count - $failed.Count), $failed.Count)
if ($failed.Count -or -not $results.Count) { exit 1 }
