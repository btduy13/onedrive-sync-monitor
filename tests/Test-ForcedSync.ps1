param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
# Daily forced sync and the 1.8.0 cycle rules (S1-S8, S11, S13), with stubs for Graph and the
# engine contract. Nothing here touches the real OneDrive client, Graph or the live data:
# LOCALAPPDATA and every data root point into a temporary folder, and time is injected.
$ErrorActionPreference = 'Stop'
# Dot-sourcing the supervisor sets its own parameters here, $SourceRoot among them.
$script:RepoRoot = $SourceRoot
$script:TestRoot = Join-Path $env:TEMP ('OdsmForcedSync-' + [guid]::NewGuid().ToString('N'))
$realMonitorFolder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OneDriveSyncMonitor'
$env:LOCALAPPDATA = Join-Path $script:TestRoot 'localappdata'
New-Item -ItemType Directory -Force -Path $env:LOCALAPPDATA | Out-Null
. (Join-Path $script:RepoRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly -DataRoot (Join-Path $script:TestRoot 'unused')
if ((Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor') -ieq $realMonitorFolder -or $DataRoot.StartsWith($realMonitorFolder, [StringComparison]::OrdinalIgnoreCase)) { throw 'Refusing to run: the test points at the real OneDriveSyncMonitor folder.' }
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
$script:Passed = New-Object 'System.Collections.Generic.List[string]'

# Test doubles, shared with the child processes of the kill tests (written to a file below).
$stubCode = @'
$script:RealRepair = ${function:Invoke-CloudPathRepair}
$script:RealChangedPaths = ${function:Get-CloudRemoteChangedPaths}
$script:RealCloudFilesState = ${function:Get-LibraryCloudFilesState}
[void](Get-LibraryCloudFilesState -Path $env:TEMP)   # load the native helper before it is stubbed
$script:Start = [DateTime]::SpecifyKind([DateTime]'2026-12-10T22:30:00', 'Utc')   # 05:30 in UTC+7
$script:Now = $script:Start
$script:OneDriveStarted = $script:Start.AddHours(-3)
$script:CloudStates = @{}
$script:CloudMissingPaths = New-LibraryPathSet
$script:Feed = @{}
$script:FeedCalls = New-Object 'System.Collections.Generic.List[object]'
$script:Repairs = New-Object 'System.Collections.Generic.List[object]'
$script:RepairHook = $null
$script:ThrottleStores = New-Object 'System.Collections.Generic.List[object]'
$script:PullRepairs = New-Object 'System.Collections.Generic.List[string]'
$script:ResolveFailures = @{}
$script:ForcedSyncHeartbeatSeconds = 1
$script:ForcedSyncSettleIntervalSeconds = 0
function Get-LibraryUtcNow { return $script:Now }
function Get-LibraryOneDriveStartedUtc { return $script:OneDriveStarted }
function Resolve-SyncLibrary {
    param($Mapping)
    if ($script:ResolveFailures.ContainsKey([string]$Mapping.Id)) { throw $script:ResolveFailures[[string]$Mapping.Id] }
    return [pscustomobject]@{ TargetType = 'SharePoint'; AuthMode = 'Delegated'; Account = $Mapping.Account; TenantId = $Mapping.TenantId; SourceRoot = $Mapping.SourceRoot
        LibraryWebUrl = $Mapping.LibraryWebUrl; SyncMode = 'BidirectionalRepair'; DriveId = ('drive-' + $Mapping.Id); SiteId = 'site' }
}
function Clear-LibraryPermissionProbeArtifacts { return 0 }
function Get-RemoteItem { param($DriveId, $RelativePath) return [pscustomobject]@{ id = 'item'; eTag = '"e,1"'; file = @{} } }
function Test-RemoteMatchesLocal { return $false }
function Set-CloudThrottleStore { param($Store) $script:ThrottleStores.Add($Store) }
function Repair-CloudInterruptedPulls { param($Config, $DataFolder) $script:PullRepairs.Add([string]$Config.DriveId); return [pscustomobject]@{ Settled = 0; PartialsDeleted = 0; Restored = 0; MovedToRecovery = 0; Running = 0; Kept = 0 } }
function Get-LibraryCloudFilesState { param($Path) if ($script:CloudStates.ContainsKey($Path)) { return $script:CloudStates[$Path] }; return 8 }
# The engine contract for the cloud change feed. The test sets pages per drive; the cursor is
# the next page. A drain checkpoints after every page (allowed: at least every 60 seconds), and
# BeforeCursorSave runs before every save of the cursor.
function Get-CloudRemoteChangedPaths {
    param($Config, [int]$MaxPages = 10, $State = $null, [switch]$Drain, [scriptblock]$ShouldStop, [int]$CheckpointSeconds = 60, $UntrackedSink, $Result, [scriptblock]$BeforeCursorSave)
    $pages = @($script:Feed[[string]$Config.DriveId])
    $position = if ([string]$State.RemoteDeltaLink -match '^page:(\d+)$') { [int]$Matches[1] } else { 0 }
    $script:FeedCalls.Add([pscustomobject]@{ Drive = [string]$Config.DriveId; Drain = [bool]$Drain; HasStop = ($null -ne $ShouldStop); MaxPages = $MaxPages; Sink = ($null -ne $UntrackedSink); From = $position; Checkpoint = $CheckpointSeconds })
    $found = New-Object 'System.Collections.Generic.List[string]'
    $read = 0; $stopped = $false; $tracked = 0; $untracked = 0; $unresolved = 0
    while ($position -lt $pages.Count -and ($Drain -or $read -lt $MaxPages)) {
        $page = $pages[$position]
        if ($page.Block) { & $page.Block }
        $position++; $read++; $unresolved += [int]$page.Unresolved
        foreach ($path in @($page.Tracked)) { if ($path) { $found.Add($path); $tracked++ } }
        foreach ($item in @($page.Untracked)) { if ($item) { if ($null -ne $UntrackedSink) { $UntrackedSink.Add($item) }; $untracked++ } }
        $State.RemoteDeltaLink = 'page:' + $position
        if ($Drain) {
            $State.PendingPaths = Add-LibraryListPaths $State.PendingPaths $found.ToArray()
            if ($BeforeCursorSave) { & $BeforeCursorSave }
            Save-CloudState $State
            if ($ShouldStop -and (& $ShouldStop)) { $stopped = $true; break }
        }
    }
    $State.PendingPaths = Add-LibraryListPaths $State.PendingPaths $found.ToArray()
    if ($BeforeCursorSave) { & $BeforeCursorSave }
    Save-CloudState $State
    if ($null -ne $Result) { $Result.Pages = $read; $Result.Complete = ($position -ge $pages.Count); $Result.Tracked = $tracked; $Result.Untracked = $untracked; $Result.Unresolved = $unresolved; $Result.Stopped = $stopped }
    return $found.ToArray()
}
function New-TestItem([string]$Path, [string]$RemoteId, [DateTime]$Modified, [switch]$Deleted, [long]$Size = 10) {
    return [pscustomobject]@{ Path = $Path; RemoteId = $RemoteId; Size = $Size; LastModifiedUtc = $Modified; Deleted = [bool]$Deleted }
}
function New-TestResult {
    param([string]$Path, $Config, [int]$Pushed = 0, [int]$Pulled = 0, [int]$Deferred = 0, [string]$Failure = '', $KnownEntry = $null)
    $entry = $KnownEntry
    if (-not $Failure -and -not $Deferred) {
        $item = Get-CloudLocalFileItemIfPresent -LiteralPath (Resolve-CloudLocalFilePath -Config $Config -RelativePath $Path)
        $signature = if ($null -ne $item) { Get-CloudLocalSignature $item } else { '' }
        $entry = New-CloudFileStateEntry -Signature $signature -RemoteItem ([pscustomobject]@{ eTag = '"e,2"'; id = 'item' }) -ContentHash 'H'
    }
    return [pscustomobject]@{ Pushed = $Pushed; Pulled = $Pulled; Adopted = 0; Deferred = $Deferred; Failed = [int][bool]$Failure
        Errors = @($(if ($Failure) { "$Path`: $Failure" })); Path = $Path; FileTracked = ($null -ne $entry); FileEntry = $entry }
}
# The engine contract for one path. Default: the cloud copy exists and matches (a baseline is
# recorded). Paths in CloudMissingPaths have no cloud copy.
function Invoke-CloudPathRepair {
    param($Config, [string]$RelativePath, [switch]$AutoCreateIfRemoteMissing, [switch]$DeferMissingRemote, [switch]$DeferCloudDownload, [switch]$NoStateSave, $KnownEntry)
    $script:Repairs.Add([pscustomobject]@{ Path = $RelativePath; AllowCreate = [bool]$AutoCreateIfRemoteMissing; DeferMissing = [bool]$DeferMissingRemote; DeferDownload = [bool]$DeferCloudDownload; NoStateSave = [bool]$NoStateSave })
    if ($script:RepairHook) { $hooked = & $script:RepairHook $RelativePath $KnownEntry ([bool]$DeferCloudDownload) $Config; if ($null -ne $hooked) { return $hooked } }
    if ($script:CloudMissingPaths.Contains($RelativePath) -and $null -eq $KnownEntry) {
        if ($AutoCreateIfRemoteMissing) { return (New-TestResult -Path $RelativePath -Config $Config -Pushed 1) }
        if ($DeferMissingRemote) { $waiting = New-TestResult -Path $RelativePath -Config $Config -Deferred 0 -Failure ''; $waiting.FileTracked = $false; $waiting.FileEntry = $null; $waiting | Add-Member -NotePropertyName Action -NotePropertyValue 'WaitingForOneDrive'; return $waiting }
        return (New-TestResult -Path $RelativePath -Config $Config -Failure 'Local-only file has no verified baseline; use an explicit migration review before upload.')
    }
    return (New-TestResult -Path $RelativePath -Config $Config)
}
function New-TestEnv {
    param([string[]]$Names = @('a'), [int]$SettleMinutes = 0, [int]$MaxMinutes = 150, [string]$Under = $script:TestRoot)
    $root = Join-Path $Under ('env-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    $data = Join-Path $root 'libraries'
    New-Item -ItemType Directory -Force -Path $data | Out-Null
    Save-LibraryJson ([pscustomobject]@{ ForcedSyncSettleMinutes = $SettleMinutes; ForcedSyncMaxMinutes = $MaxMinutes; HandoffMinutes = 10; TransferThreads = 1 }) (Join-Path $root 'config.json')
    # The day's scheduled run is already handled, so a request starts a manual run.
    $slot = Get-LibraryForcedSlot -NowUtc $script:Now -Time '05:00' -TimeZoneId 'SE Asia Standard Time'
    Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = $slot.Id }) (Join-Path $data 'forced-sync-schedule.json')
    $libraries = @(foreach ($name in $Names) {
        $source = Join-Path $root ('source-' + $name)
        New-Item -ItemType Directory -Force -Path $source | Out-Null
        $mapping = [pscustomobject]@{ Id = 'lib-' + $name; Name = 'Library ' + $name; SourceRoot = $source; LibraryWebUrl = 'https://contoso.invalid/sites/' + $name
            TenantId = 'tenant'; Account = 'user@contoso.invalid'; Kind = 'SharePoint'; Status = 'Discovered' }
        $folder = Join-Path $data $mapping.Id
        New-Item -ItemType Directory -Force -Path $folder | Out-Null
        Save-LibraryJson ([pscustomobject]@{ DriveId = 'drive-' + $mapping.Id; Account = $mapping.Account; TenantId = 'tenant' }) (Join-Path $folder 'permission.json')
        [pscustomobject]@{ Name = $name; Source = $source; Folder = $folder; Mapping = $mapping; DriveId = 'drive-' + $mapping.Id; StatePath = (Join-Path $folder 'state.json') }
    })
    return [pscustomobject]@{ Root = $data; Libraries = $libraries; Mappings = @($libraries | ForEach-Object { $_.Mapping }); Lib = $libraries[0] }
}
function Add-TestFile {
    param($Library, [string]$Path, [string]$Text = 'content')
    $full = Join-Path $Library.Source $Path
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $full))
    [IO.File]::WriteAllText($full, $Text)
    return $full
}
function Edit-TestState {
    param($Library, [scriptblock]$Change)
    $state = Read-CloudState -Path $Library.StatePath
    & $Change $state
    Save-CloudState -State $state -Path $Library.StatePath
}
function Add-TestBaseline {
    param($Library, [string]$Path)
    $full = Join-Path $Library.Source $Path
    $entry = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature (Get-Item -LiteralPath $full)) -RemoteItem ([pscustomobject]@{ eTag = '"e,1"'; id = 'item' }) -ContentHash 'H'
    Edit-TestState $Library { param($state) $state.Files[$Path] = $entry }.GetNewClosure()
}
function Read-TestRecord { param($Env) return Read-LibraryJson (Join-Path $Env.Root 'forced-sync.json') }
function Invoke-TestForcedRun {
    param($Env)
    # A manual request and one supervisor check: the run starts, runs to its end and is recorded.
    [IO.File]::WriteAllText((Join-Path $Env.Root 'forced-sync.request'), '{"RequestedUtc":"2026-12-10T22:30:00Z","RequestedBy":"test"}')
    $DataRoot = $Env.Root
    Invoke-LibraryForcedSyncCheck -Mappings $Env.Mappings -Root $Env.Root
    return Read-TestRecord $Env
}
function Reset-TestDoubles {
    $script:Now = $script:Start; $script:OneDriveStarted = $script:Start.AddHours(-3)
    $script:CloudStates = @{}; $script:CloudMissingPaths = New-LibraryPathSet; $script:Feed = @{}; $script:ResolveFailures = @{}
    $script:FeedCalls.Clear(); $script:Repairs.Clear(); $script:RepairHook = $null; $script:ThrottleStores.Clear(); $script:PullRepairs.Clear()
}
# The scenario the kill tests run in a child process and finish here: five untracked files, a
# tracked drawing whose newer cloud version OneDrive owes (so Settle has work), three feed pages.
function Set-KillScenario {
    param($Env)
    $lib = $Env.Lib
    # The feed's untracked changes are applied here: the cloud size (10 bytes) and cloud time.
    $modified = $script:Start.AddDays(-2)
    foreach ($i in 1..5) { [IO.File]::SetLastWriteTimeUtc((Add-TestFile $lib "docs\f$i.txt" 'ten bytes!'), $modified) }
    [void](Add-TestFile $lib 'docs\pull.dwg')
    Add-TestBaseline $lib 'docs\pull.dwg'
    $script:Feed[$lib.DriveId] = @(
        @{ Tracked = @('docs\pull.dwg'); Untracked = @(New-TestItem 'docs\f1.txt' 'r1' $modified) },
        @{ Tracked = @(); Untracked = @(New-TestItem 'docs\f2.txt' 'r2' $modified) },
        @{ Tracked = @(); Untracked = @(New-TestItem 'docs\f3.txt' 'r3' $modified) })
    $script:RepairHook = {
        param($Path, $Known, $DeferDownload, $Config)
        if ($Path -ne 'docs\pull.dwg') { return $null }
        if ($DeferDownload) { return (New-TestResult -Path $Path -Config $Config -Deferred 1 -KnownEntry $Known) }
        return (New-TestResult -Path $Path -Config $Config -Pulled 1)
    }
    Save-LibraryJson ([pscustomobject]@{ ForcedSyncSettleMinutes = 30; ForcedSyncMaxMinutes = 150; HandoffMinutes = 10; TransferThreads = 1 }) (Join-Path (Split-Path -Parent $Env.Root) 'config.json')
}
'@
$stubFile = Join-Path $script:TestRoot 'stubs.ps1'
[IO.File]::WriteAllText($stubFile, $stubCode)
. $stubFile

try {
# ---- 1. Schedule: due, not due, catch-up, missed, once per day across the zone boundary -----
& {
    $root = Join-Path $script:TestRoot 'schedule\libraries'
    New-Item -ItemType Directory -Force -Path $root | Out-Null
    $DataRoot = $root
    $options = Get-LibrarySyncOptions
    Assert ($options.ForcedSyncTime -eq '05:00' -and $options.ForcedSyncTimeZone -eq 'SE Asia Standard Time' -and $options.ForcedSyncMaxMinutes -eq 150 -and $options.ForcedSyncSettleMinutes -eq 30 -and $options.ForcedSyncCatchUpHours -eq 3) 'Forced-sync defaults differ from the plan.'
    $utc = { param($text) [DateTime]::SpecifyKind([DateTime]$text, 'Utc') }
    $marker = { param($id) Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = $id }) (Join-Path $root 'forced-sync-schedule.json') }
    & $marker '20261210-0500'
    Assert ($null -eq (Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T21:59:00') -Options $options -Root $root)) 'A run was due at 04:59.'
    $due = Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T22:00:00') -Options $options -Root $root
    Assert ($due.Action -eq 'Run' -and $due.Trigger -eq 'Schedule' -and $due.Slot.Id -eq '20261211-0500' -and $due.Slot.Utc -eq (& $utc '2026-12-10T22:00:00')) 'The 05:00 run (22:00 UTC) was not due.'
    # Catch-up within 3 hours of the due time, missed after: also when the supervisor was running
    # at the due time but busy, because engineers are at work by then (A6).
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T00:59:00') -Options $options -Root $root).Action -eq 'Run') 'A late start within the catch-up window did not run.'
    $missed = Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T01:01:00') -Options $options -Root $root
    Assert ($missed.Action -eq 'Missed') "A start after the catch-up window was $($missed.Action)."
    $busy = Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T05:00:00') -Options $options -Root $root
    Assert ($busy.Action -eq 'Missed') "A run whose first chance came 7 hours late was $($busy.Action), not missed (A6)."
    # The missed run is recorded once, as Failed with "missed", and the day is then handled.
    $script:Now = & $utc '2026-12-11T01:01:00'
    Invoke-LibraryForcedSyncCheck -Mappings @() -Root $root
    $record = Read-LibraryJson (Join-Path $root 'forced-sync.json')
    Assert ($record.RunId -eq '20261211-0500' -and $record.Status -eq 'Failed' -and $record.Summary -match 'missed' -and $record.Stage -eq 'Done') 'The missed run was not recorded as Failed "missed".'
    Assert ($null -eq (Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T02:00:00') -Options $options -Root $root)) 'A missed day was recorded twice.'
    # A continuation ('<RunId>-2') counts for its day even when the schedule file is torn.
    $recordPath = Join-Path $root 'forced-sync.json'; $schedulePath = Join-Path $root 'forced-sync-schedule.json'
    $savedRecord = [IO.File]::ReadAllText($recordPath); $savedSchedule = [IO.File]::ReadAllText($schedulePath)
    Save-LibraryJson ([pscustomobject]@{ RunId = '20261211-0500-2'; Trigger = 'Resume'; Status = 'Completed'; Stage = 'Done' }) $recordPath
    [IO.File]::WriteAllText($schedulePath, '{"LastScheduled')
    $again = Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T23:30:00') -Options $options -Root $root
    Assert ($null -eq $again) "After a continuation, a torn schedule file let the day run again: $($again.Action)."
    [IO.File]::WriteAllText($recordPath, $savedRecord); [IO.File]::WriteAllText($schedulePath, $savedSchedule)
    # Once per day: the next day is due at its own 05:00, not before.
    Assert ($null -eq (Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T21:59:00') -Options $options -Root $root)) 'A second run was due the same day.'
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T22:00:00') -Options $options -Root $root).Slot.Id -eq '20261212-0500') 'The next day was not due.'
    # The configured zone decides, not the machine's (this machine is not in Sydney).
    Assert ([TimeZoneInfo]::Local.Id -ne 'AUS Eastern Standard Time') 'The test needs a machine zone other than Sydney.'
    $sydney = Get-LibrarySyncOptions; $sydney.ForcedSyncTimeZone = 'AUS Eastern Standard Time'
    & $marker '20261210-0500'
    # No run record at all: a .last-good copy would be read in its place (an interrupted save).
    Remove-Item -LiteralPath (Join-Path $root 'forced-sync.json'), (Join-Path $root 'forced-sync.json.last-good')
    Assert ($null -eq (Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T17:59:00') -Options $sydney -Root $root)) 'Sydney 04:59 was due.'
    $sydneyDue = Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T18:00:00') -Options $sydney -Root $root
    Assert ($sydneyDue.Action -eq 'Run' -and $sydneyDue.Slot.Id -eq '20261211-0500') 'Sydney 05:00 (18:00 UTC) was not due.'
    $unknown = Get-LibrarySyncOptions; $unknown.ForcedSyncTimeZone = 'No Such Zone'
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T22:00:00') -Options $unknown -Root $root).Slot.Id -eq '20261211-0500') 'An unknown zone did not fall back to UTC+7 like the monitor.'
    # Off: the day is marked handled without a run. First start long after the due time: no "missed".
    $off = Get-LibrarySyncOptions; $off.ForcedSyncEnabled = $false
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T22:30:00') -Options $off -Root $root).Action -eq 'Skip') 'Forced sync ran while it was off.'
    Remove-Item -LiteralPath (Join-Path $root 'forced-sync-schedule.json'), (Join-Path $root 'forced-sync-schedule.json.last-good')
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T09:00:00') -Options $options -Root $root).Action -eq 'Skip') 'The first start of 1.8.0 reported a missed run.'
    # Manual request when the day is handled; a Running record resumes or is closed.
    & $marker '20261211-0500'
    [IO.File]::WriteAllText((Join-Path $root 'forced-sync.request'), '{}')
    $manual = Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T09:00:00') -Options $options -Root $root
    Assert ($manual.Action -eq 'Run' -and $manual.Trigger -eq 'Manual') 'A manual request did not start a run.'
    & $marker '20261210-0500'
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-10T22:10:00') -Options $options -Root $root).Trigger -eq 'Schedule') 'A request took the place of the due scheduled run.'
    Remove-Item -LiteralPath (Join-Path $root 'forced-sync.request')
    Save-LibraryJson ([ordered]@{ RunId = '20261211-0500'; Status = 'Running'; Stage = 'Transfers'; DeadlineUtc = '2026-12-11T00:30:00.0000000Z'; Libraries = @() }) (Join-Path $root 'forced-sync.json') -Stream
    Assert ((Get-LibraryForcedSyncAction -NowUtc (& $utc '2026-12-11T00:00:00') -Options $options -Root $root).Action -eq 'Resume') 'A Running record before its deadline was not resumed.'
    $script:Now = & $utc '2026-12-11T00:31:00'
    Invoke-LibraryForcedSyncCheck -Mappings @() -Root $root
    $closed = Read-LibraryJson (Join-Path $root 'forced-sync.json')
    Assert ($closed.RunId -eq '20261211-0500' -and $closed.Status -eq 'Incomplete' -and $closed.Summary -match 'deadline passed' -and $closed.FinishedUtc) 'A Running record past its deadline was not closed Incomplete under its own RunId.'
    Reset-TestDoubles
    $script:Passed.Add('schedule')
}

# ---- 2. A full run: Completed with a review item; every stage's effect ----------------------
$env2 = New-TestEnv
& {
    $lib = $env2.Lib
    foreach ($path in 'docs\a.dwg', 'docs\b.pdf', 'eod\x.bak', 'old\r.dwg') { [void](Add-TestFile $lib $path) }
    Add-TestBaseline $lib 'docs\a.dwg'
    Edit-TestState $lib {
        param($state)
        $state.ReviewPaths = @('old\r.dwg'); $state.ReviewReasons['old\r.dwg'] = 'Local and cloud versions both changed; manual conflict review required.'
        # The evening sweep is not due: end-of-day files are in the forced run all the same.
        $state.LastEveningSweepUtc = [DateTime]::UtcNow.ToString('o')
    }
    $bItem = Get-Item -LiteralPath (Join-Path $lib.Source 'docs\b.pdf')
    $bTime = $bItem.LastWriteTimeUtc
    # Applied: OneDrive wrote the cloud version (its size, its time) to docs\b.pdf.
    $script:Feed[$lib.DriveId] = @(
        @{ Tracked = @('docs\a.dwg'); Untracked = @((New-TestItem 'docs\b.pdf' 'rb' $bTime -Size $bItem.Length), (New-TestItem '' 'gone' $bTime -Deleted)) },
        @{ Tracked = @(); Untracked = @() })
    $record = Invoke-TestForcedRun $env2
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Completed' -and $record.Trigger -eq 'Manual' -and $record.RunId -match '^\d{8}-\d{4}-M$') "Run status $($record.Status) / $($record.RunId): $($record.Summary)"
    Assert ($record.Summary -match 'up to date' -and $record.Summary -match '1 file waits for manual review') "Summary: $($record.Summary)"
    foreach ($field in 'RunId', 'Trigger', 'DueLocal', 'StartedUtc', 'FinishedUtc', 'DeadlineUtc', 'HeartbeatUtc', 'Status', 'Stage', 'CurrentLibrary', 'OneDriveRunning', 'Libraries', 'Summary') { Assert ($null -ne $record.PSObject.Properties[$field]) "Record field $field is missing." }
    foreach ($field in 'Id', 'Name', 'Status', 'CloudChanges', 'LocalSwept', 'Pulled', 'Pushed', 'Verified', 'WaitingForOneDrive', 'Stuck', 'Review', 'Pending', 'Failed', 'CloudNotApplied', 'NotAppliedPaths', 'DeltaComplete', 'SweepComplete', 'Error') { Assert ($null -ne $entry.PSObject.Properties[$field]) "Library field $field is missing." }
    Assert ($record.Stage -eq 'Done' -and $entry.Status -eq 'Completed' -and $entry.DeltaComplete -and $entry.SweepComplete -and $entry.Pending -eq 0 -and $entry.Review -eq 1) 'The library did not finish every stage.'
    Assert ($entry.Verified -eq 3 -and $entry.Pushed -eq 0 -and $entry.CloudChanges -eq 3 -and $entry.LocalSwept -ge 7) "Verified $($entry.Verified), changes $($entry.CloudChanges), swept $($entry.LocalSwept)."
    # CloudChanges drained with a working stop callback; LocalSweep covered the tree; Transfers took the end-of-day file.
    $drains = @($script:FeedCalls | Where-Object { $_.Drain })
    Assert ($drains.Count -eq 1 -and $drains[0].HasStop -and $drains[0].Sink -and $drains[0].Checkpoint -eq 60) 'The cloud changes were not drained with -Drain, -ShouldStop and the sink.'
    Assert (@($script:Repairs | Where-Object { $_.Path -eq 'eod\x.bak' }).Count -eq 1) 'The end-of-day file was left out of the forced run.'
    Assert (@($script:Repairs | Where-Object { $_.Path -eq 'old\r.dwg' }).Count -eq 0) 'A review item was transferred.'
    Assert (@($script:Repairs | Where-Object { $_.AllowCreate -or -not $_.DeferMissing -or -not $_.NoStateSave }).Count -eq 0) 'A worker was allowed to create a cloud file outside a stall rescue.'
    # One throttle store for every worker.
    Assert ($script:ThrottleStores.Count -eq $script:Repairs.Count -and @($script:ThrottleStores | Where-Object { -not [object]::ReferenceEquals($_, $script:LibraryThrottleStore) }).Count -eq 0) 'Workers did not share one throttle store.'
    $scan = Read-LibraryJson (Join-Path $lib.Folder 'forced-scan.json')
    Assert ($scan.RunId -eq $record.RunId -and $scan.TreeComplete -and $scan.KnownComplete) 'The forced sweep cursor is not tied to the run or not complete.'
    Assert (-not (Test-Path -LiteralPath (Join-Path $env2.Root 'forced-sync.request'))) 'The request was not removed.'
    $status = Read-LibraryJson (Join-Path $env2.Root 'status.json')
    Assert (@($status.Libraries)[0].Id -eq $lib.Mapping.Id -and $null -ne @($status.Libraries)[0].PSObject.Properties['LastTransferUtc']) 'status.json lost Id or LastTransferUtc.'
    # Idempotent: a second run right after finds nothing to do; a check without a request starts nothing.
    $repairs = $script:Repairs.Count
    $again = Invoke-TestForcedRun $env2
    $againEntry = @($again.Libraries)[0]
    Assert ($again.RunId -ne $record.RunId -and $again.RunId -like '*-M' -and $again.Status -eq 'Completed') "The second run was $($again.Status) as $($again.RunId)."
    Assert ($script:Repairs.Count -eq $repairs -and $againEntry.Verified -eq 0 -and $againEntry.Pushed -eq 0 -and $againEntry.Pulled -eq 0) 'The second run transferred again.'
    $DataRoot = $env2.Root
    Invoke-LibraryForcedSyncCheck -Mappings $env2.Mappings -Root $env2.Root
    Assert ((Read-TestRecord $env2).RunId -eq $again.RunId) 'A check without a request started a run.'
    Reset-TestDoubles
    $script:Passed.Add('full run, idempotence')
}

# ---- 3. The whole queue: more than 2,000 to examine and 5,000 untracked ---------------------
& {
    $env3 = New-TestEnv
    $lib = $env3.Lib
    foreach ($i in 1..5200) { [void](Add-TestFile $lib ('bulk\d{0}\f{1}.txt' -f ($i % 26), $i)) }
    $record = Invoke-TestForcedRun $env3
    $entry = @($record.Libraries)[0]
    Assert ($entry.Verified -eq 5200 -and $entry.Pending -eq 0 -and $record.Status -eq 'Completed') "Forced run verified $($entry.Verified) of 5,200 queued files ($($record.Summary))."
    # A normal cycle keeps admitting new untracked finds only up to 5,000; nothing queued is evicted.
    $state = @{ Files = @{ 't0' = @{} }; PendingPaths = @(@(1..5000 | ForEach-Object { "u$_" }) + @('t0')) }
    $normal = Join-LibraryQueue -State $state -Paths @('new1', 'new2', 't0') -UntrackedCap 5000
    Assert ($normal.Count -eq 5001 -and $normal[-1] -eq 't0') 'A normal cycle admitted untracked finds past 5,000 or dropped a queued path.'
    $state.Files['t1'] = @{}
    Assert ((Join-LibraryQueue -State $state -Paths @('t1') -UntrackedCap 5000)[-1] -eq 't1') 'A tracked cloud change was not admitted past the untracked cap.'
    Assert ((Join-LibraryQueue -State $state -Paths @('new1', 'new2') -UntrackedCap 0).Count -eq 5003) 'The forced run capped untracked finds.'
    $state.PendingPaths = @(1..6000 | ForEach-Object { "e$_" })
    Assert ((Join-LibraryQueue -State $state -Paths @() -UntrackedCap 5000).Count -eq 6000) 'Queued untracked paths past 5,000 were evicted (their timers would be lost).'
    Reset-TestDoubles
    $script:Passed.Add('whole queue past 2,000 and 5,000 (S5)')
}

# ---- 4. The drain stops on the stop file after the page it is on (S4) -----------------------
& {
    $env4 = New-TestEnv
    $lib = $env4.Lib
    $stopFile = Join-Path $env4.Root 'supervisor.stop'
    $old = [DateTime]::UtcNow.AddDays(1)
    $script:Feed[$lib.DriveId] = @(foreach ($i in 1..5) {
        $page = @{ Tracked = @(); Untracked = @(New-TestItem "cloud\p$i.dwg" "r$i" $old) }
        if ($i -eq 3) { $page.Block = [scriptblock]::Create("[IO.File]::WriteAllText('$stopFile', 'operator 2026-12-10T22:31:00.0000000Z')") }
        $page
    })
    $record = Invoke-TestForcedRun $env4
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match 'paused by the operator') "Paused run: $($record.Status) $($record.Summary)"
    Assert (-not $entry.DeltaComplete -and -not $entry.SweepComplete -and $entry.CloudNotApplied -eq 3) "Drain did not stop after page 3 (awaiting $($entry.CloudNotApplied))."
    Assert ((Read-CloudState -Path $lib.StatePath).RemoteDeltaLink -eq 'page:3') 'The cursor was not saved where the drain stopped.'
    Assert (@(Read-LibraryJson (Join-Path $lib.Folder 'awaiting.json')).Count -eq 3) 'awaiting.json does not hold the three pages read.'
    # Interactive pause: same, with its own reason.
    [IO.File]::WriteAllText($stopFile, 'interactive 4242 2026-12-10T22:31:00.0000000Z')
    $DataRoot = $env4.Root
    Assert ((Get-LibraryStopReason) -eq 'Interactive') 'An interactive pause was read as an operator pause.'
    [IO.File]::WriteAllText($stopFile, '')
    Assert ((Get-LibraryStopReason) -eq 'Paused') 'An empty stop file was not an operator pause.'
    Write-LibraryOperatorPause $env4.Root
    Assert ([IO.File]::ReadAllText($stopFile) -match '^operator \d{4}-\d\d-\d\dT') '-Disable did not write "operator <utc>" over the old pause.'
    Remove-Item -LiteralPath $stopFile
    $record = Invoke-TestForcedRun $env4
    Assert (@($record.Libraries)[0].DeltaComplete -and @(Read-LibraryJson (Join-Path $lib.Folder 'awaiting.json')).Count -eq 5) 'The next run did not continue the drain from page 3.'
    Assert ($script:FeedCalls[-1].From -eq 3) 'The next drain did not start at the saved cursor.'
    Reset-TestDoubles
    $script:Passed.Add('drain with ShouldStop, operator and interactive pause (S4, S11)')
}

# ---- 5. Final status rules: stuck, awaiting, failed path, deadline, interactive pause, blocked ---
& {
    # Stuck: an untracked file OneDrive has not synced for an hour, no stall reported.
    $env5 = New-TestEnv
    $full = Add-TestFile $env5.Lib 'docs\stuck.dwg'
    $script:CloudStates[$full] = 0
    Edit-TestState $env5.Lib { param($state) $state.PendingPaths = @('docs\stuck.dwg'); $state.UnsyncedSince['docs\stuck.dwg'] = $script:Now.AddHours(-1).ToString('o') }
    $record = Invoke-TestForcedRun $env5
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match '1 file is stuck' -and @($record.Libraries)[0].Stuck -eq 1) "Stuck: $($record.Summary)"
    Assert ($script:Repairs.Count -eq 0) 'A stuck file OneDrive owns was transferred.'
    Reset-TestDoubles

    # Awaiting: a cloud change OneDrive has not applied.
    $env5 = New-TestEnv
    $script:Feed[$env5.Lib.DriveId] = @(@{ Tracked = @(); Untracked = @(New-TestItem 'cloud\new.dwg' 'rn' ([DateTime]::UtcNow)) })
    $record = Invoke-TestForcedRun $env5
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match '1 cloud change is not yet applied' -and $entry.CloudNotApplied -eq 1 -and @($entry.NotAppliedPaths) -contains 'cloud\new.dwg') "Awaiting: $($record.Summary)"
    Reset-TestDoubles

    # Failed path: tried twice in the run, then left for the next normal cycle (S8).
    $env5 = New-TestEnv
    [void](Add-TestFile $env5.Lib 'docs\bad.dwg'); [void](Add-TestFile $env5.Lib 'docs\good.dwg')
    # Each failure takes a minute: without the limit the run would retry until its deadline.
    $script:RepairHook = { param($Path, $Known, $DeferDownload, $Config) if ($Path -eq 'docs\bad.dwg') { $script:Now = $script:Now.AddMinutes(1); return (New-TestResult -Path $Path -Config $Config -Failure 'HTTP 500 from Graph') } }
    $record = Invoke-TestForcedRun $env5
    $entry = @($record.Libraries)[0]
    Assert (@($script:Repairs | Where-Object { $_.Path -eq 'docs\bad.dwg' }).Count -eq 2) "The failing path was tried $(@($script:Repairs | Where-Object { $_.Path -eq 'docs\bad.dwg' }).Count) times in one run."
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match '1 file failed' -and $entry.Failed -eq 1 -and $entry.Error -match 'HTTP 500' -and $entry.Verified -eq 1 -and $entry.Pending -eq 1) "Failed path: $($record.Summary)"
    $DataRoot = $env5.Root
    [void](Invoke-LibraryCycle -Mapping $env5.Lib.Mapping -Root $env5.Root)
    Assert (@($script:Repairs | Where-Object { $_.Path -eq 'docs\bad.dwg' }).Count -eq 3) 'The next normal cycle did not try the failed path again.'
    Reset-TestDoubles

    # Deadline: the clock passes it during the transfers; the rest stays queued.
    $env5 = New-TestEnv -MaxMinutes 30
    foreach ($i in 1..3) { [void](Add-TestFile $env5.Lib "docs\d$i.txt") }
    $script:RepairHook = { param($Path, $Known, $DeferDownload, $Config) $script:Now = $script:Start.AddMinutes(31); return $null }
    $record = Invoke-TestForcedRun $env5
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match 'deadline passed' -and $script:Repairs.Count -eq 1 -and @($record.Libraries)[0].Pending -eq 2) "Deadline: $($script:Repairs.Count) transfers, $($record.Summary)"
    Reset-TestDoubles

    # Interactive pause during the transfers: no new transfer starts.
    $env5 = New-TestEnv
    foreach ($i in 1..3) { [void](Add-TestFile $env5.Lib "docs\i$i.txt") }
    $stopFile = Join-Path $env5.Root 'supervisor.stop'
    $script:RepairHook = [scriptblock]::Create("param(`$Path) [IO.File]::WriteAllText('$stopFile', 'interactive 4242 2026-12-10T22:31:00Z'); return `$null")
    $record = Invoke-TestForcedRun $env5
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match 'paused for a manual action' -and $script:Repairs.Count -eq 1) "Interactive pause: $($script:Repairs.Count) transfers, $($record.Summary)"
    Reset-TestDoubles

    # Blocked library: the other one still completes; the run is Incomplete.
    $env5 = New-TestEnv -Names 'a', 'b'
    $script:ResolveFailures['lib-b'] = 'Graph is unavailable'
    $record = Invoke-TestForcedRun $env5
    $a = @($record.Libraries | Where-Object Id -eq 'lib-a')[0]; $b = @($record.Libraries | Where-Object Id -eq 'lib-b')[0]
    Assert ($a.Status -eq 'Completed' -and $b.Status -eq 'Blocked' -and $b.Error -match 'Graph is unavailable') 'A blocked library was not reported, or it blocked the other.'
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match '1 library was blocked') "Blocked: $($record.Summary)"
    Reset-TestDoubles
    $script:Passed.Add('status rules: stuck, awaiting, failed twice (S8), deadline, interactive pause, blocked')
}

# ---- 6. Settle: waits for hand-off timers, and ends on its limit ------------------------------
& {
    $env6 = New-TestEnv -SettleMinutes 30
    [void](Add-TestFile $env6.Lib 'docs\pull.dwg')
    Add-TestBaseline $env6.Lib 'docs\pull.dwg'
    $script:Feed[$env6.Lib.DriveId] = @(@{ Tracked = @('docs\pull.dwg'); Untracked = @() })
    $script:RepairHook = {
        param($Path, $Known, $DeferDownload, $Config)
        if ($DeferDownload) { return (New-TestResult -Path $Path -Config $Config -Deferred 1 -KnownEntry $Known) }
        return (New-TestResult -Path $Path -Config $Config -Pulled 1)
    }
    $script:settleWaits = 0
    function Wait-LibraryForcedSettle { param($Seconds) $script:settleWaits++; $script:Now = $script:Now.AddMinutes(6) }
    $record = Invoke-TestForcedRun $env6
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Completed' -and $entry.Pulled -eq 1 -and $script:settleWaits -eq 2) "Settle: $($record.Status), pulled $($entry.Pulled), waits $($script:settleWaits): $($record.Summary)"
    Assert ((@($script:Repairs | ForEach-Object { $_.DeferDownload }) -join ',') -eq 'True,False') 'OneDrive did not get its 10 minutes before the pull.'
    Reset-TestDoubles

    $env6 = New-TestEnv -SettleMinutes 30
    $full = Add-TestFile $env6.Lib 'docs\stuck.dwg'
    $script:CloudStates[$full] = 0
    $script:settleWaits = 0
    $record = Invoke-TestForcedRun $env6
    Assert ($record.Status -eq 'Incomplete' -and $record.Summary -match 'settle time ended' -and $script:settleWaits -eq 5) "Settle limit: waits $($script:settleWaits), $($record.Summary)"
    Reset-TestDoubles
    $script:Passed.Add('settle: hand-off timers and limit')
}

# ---- 7. The heartbeat stays fresh during a long transfer ------------------------------------
& {
    $env7 = New-TestEnv
    [void](Add-TestFile $env7.Lib 'docs\slow.dwg')
    $recordPath = Join-Path $env7.Root 'forced-sync.json'
    $script:beats = New-Object 'System.Collections.Generic.List[string]'
    $script:RepairHook = [scriptblock]::Create(@"
foreach (`$i in 1..12) {
    Start-Sleep -Milliseconds 400
    try { `$seen = Read-LibraryJson '$recordPath'; if (`$seen.Status -eq 'Running' -and `$seen.Stage -eq 'Transfers') { `$script:beats.Add([string]`$seen.HeartbeatUtc) } } catch { }
}
return `$null
"@)
    $record = Invoke-TestForcedRun $env7
    $distinct = @($script:beats | Select-Object -Unique)
    $last = ConvertTo-LibraryUtc $distinct[-1]
    Assert ($distinct.Count -ge 3) "Only $($distinct.Count) heartbeats were written during a 5-second transfer."
    Assert (([DateTime]::UtcNow - $last).TotalSeconds -lt 5 -and $record.Status -eq 'Completed') 'The heartbeat was stale during the transfer.'
    Reset-TestDoubles
    $script:Passed.Add('heartbeat during a long transfer')
}

# ---- 8. Resume after the process is killed in each stage --------------------------------------
foreach ($stage in 'CloudChanges', 'LocalSweep', 'Transfers', 'Settle') {
    $env8 = New-TestEnv
    Set-KillScenario $env8
    $marker = Join-Path $env8.Root ('killed-' + $stage)
    $envFile = Join-Path $env8.Root 'env.json'
    Save-LibraryJson ([pscustomobject]@{ Root = $env8.Root; Mappings = $env8.Mappings }) $envFile
    $child = Join-Path $script:TestRoot ('child-' + $stage + '.ps1')
    [IO.File]::WriteAllText($child, @"
`$ErrorActionPreference = 'Stop'
. '$($script:RepoRoot)\MultiLibrarySync.ps1' -LoadFunctionsOnly -DataRoot 'unused'
. '$stubFile'
`$info = Read-LibraryJson '$envFile'
`$env8 = [pscustomobject]@{ Root = `$info.Root; Mappings = @(`$info.Mappings); Lib = [pscustomobject]@{ DriveId = 'drive-' + @(`$info.Mappings)[0].Id } }
`$script:ForcedSyncTransferBatch = 2
`$hook = { [IO.File]::WriteAllText('$marker', 'x'); Start-Sleep -Seconds 600 }
`$pages = @(
    @{ Tracked = @('docs\pull.dwg'); Untracked = @(New-TestItem 'docs\f1.txt' 'r1' (`$script:Start.AddDays(-2))) },
    @{ Tracked = @(); Untracked = @(New-TestItem 'docs\f2.txt' 'r2' (`$script:Start.AddDays(-2))) },
    @{ Tracked = @(); Untracked = @(New-TestItem 'docs\f3.txt' 'r3' (`$script:Start.AddDays(-2))) })
`$script:Feed[`$env8.Lib.DriveId] = `$pages
`$script:RepairHook = {
    param(`$Path, `$Known, `$DeferDownload, `$Config)
    if ('$stage' -eq 'Transfers' -and `$script:Repairs.Count -eq 3) { & `$hook }
    if (`$Path -ne 'docs\pull.dwg') { return `$null }
    if (`$DeferDownload) { return (New-TestResult -Path `$Path -Config `$Config -Deferred 1 -KnownEntry `$Known) }
    return (New-TestResult -Path `$Path -Config `$Config -Pulled 1)
}
switch ('$stage') {
    'CloudChanges' { `$pages[1].Block = `$hook }
    'LocalSweep' { `$script:sweepCalls = 0; `$script:realSweep = `${function:Get-LibraryLocalChangedPaths}; function Get-LibraryLocalChangedPaths { `$script:sweepCalls++; if (`$script:sweepCalls -eq 2) { Start-Sleep -Seconds 3; & `$hook }; & `$script:realSweep @args } }
    'Settle' { function Wait-LibraryForcedSettle { & `$hook } }
}
[IO.File]::WriteAllText((Join-Path `$info.Root 'forced-sync.request'), '{}')
`$DataRoot = `$info.Root
Invoke-LibraryForcedSyncCheck -Mappings @(`$info.Mappings) -Root `$info.Root
"@)
    $process = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $child) -PassThru -WindowStyle Hidden -RedirectStandardError (Join-Path $env8.Root 'child-error.txt')
    $waited = [Diagnostics.Stopwatch]::StartNew()
    while (-not (Test-Path -LiteralPath $marker) -and -not $process.HasExited -and $waited.Elapsed.TotalSeconds -lt 90) { Start-Sleep -Milliseconds 200 }
    $childFailure = if ($process.HasExited) { [IO.File]::ReadAllText((Join-Path $env8.Root 'child-error.txt')) } else { '' }
    Assert (Test-Path -LiteralPath $marker) "$stage`: the child never reached its kill point. $childFailure"
    Start-Sleep -Seconds 3   # let the heartbeat thread publish the latest counters
    Stop-Process -Id $process.Id -Force
    $process.WaitForExit()
    $killed = Read-TestRecord $env8
    Assert ($killed.Status -eq 'Running' -and $killed.Stage -eq $stage -and @($killed.Libraries)[0].Status -eq 'Incomplete') "$stage`: the killed run's record says $($killed.Status)/$($killed.Stage)/$(@($killed.Libraries)[0].Status)."
    # The supervisor starts again: the same run continues where it stopped.
    $script:Repairs.Clear(); $script:FeedCalls.Clear()
    $script:RepairHook = {
        param($Path, $Known, $DeferDownload, $Config)
        if ($Path -ne 'docs\pull.dwg') { return $null }
        if ($DeferDownload) { return (New-TestResult -Path $Path -Config $Config -Deferred 1 -KnownEntry $Known) }
        return (New-TestResult -Path $Path -Config $Config -Pulled 1)
    }
    function Wait-LibraryForcedSettle { param($Seconds) $script:Now = $script:Now.AddMinutes(6) }
    $DataRoot = $env8.Root
    Invoke-LibraryForcedSyncCheck -Mappings $env8.Mappings -Root $env8.Root
    $done = Read-TestRecord $env8
    $entry = @($done.Libraries)[0]
    Assert ($done.RunId -eq $killed.RunId -and $done.Status -eq 'Completed' -and $entry.Pulled -eq 1 -and $entry.Verified -eq 5 -and $entry.Pending -eq 0) "$stage`: resumed run $($done.RunId) $($done.Status), pulled $($entry.Pulled), verified $($entry.Verified): $($done.Summary)"
    switch ($stage) {
        # The change counter is published every 10 seconds: pages read in the seconds before a
        # kill are not counted again (the counter is a report, the cursor and queue are exact).
        'CloudChanges' { Assert ($script:FeedCalls[0].From -eq 1 -and $entry.CloudChanges -ge 2 -and $entry.DeltaComplete) 'The resumed drain did not continue from the saved cursor.' }
        'LocalSweep' { Assert ($killed.Libraries[0].LocalSwept -gt 0 -and $entry.LocalSwept -eq $killed.Libraries[0].LocalSwept) 'The resumed sweep walked the tree again.' }
        'Transfers' { Assert (@($script:Repairs | Where-Object { $_.Path -eq 'docs\f1.txt' }).Count -eq 0) 'A file verified before the kill was transferred again.' }
        'Settle' { Assert (@($script:Repairs | Where-Object { $_.Path -like 'docs\f*' }).Count -eq 0 -and $done.Stage -eq 'Done') 'The resumed settle redid the earlier stages.' }
    }
    Remove-Item -Path Function:\Wait-LibraryForcedSettle
    Reset-TestDoubles
}
$script:Passed.Add('resume after a kill in CloudChanges, LocalSweep, Transfers and Settle')

# ---- 9. S1 with the real hand-off and the real worker ------------------------------------------
& {
    $env9 = New-TestEnv
    $lib = $env9.Lib
    $DataRoot = $env9.Root
    [void](Add-TestFile $lib 'docs\gone.dwg' 'deleted in SharePoint, OneDrive has not applied it')
    # A5: the same for a tracked file (its deletion arrives as a tracked cloud change).
    [void](Add-TestFile $lib 'docs\tracked-gone.dwg' 'tracked, deleted in SharePoint')
    Add-TestBaseline $lib 'docs\tracked-gone.dwg'
    $rescue = Add-TestFile $lib 'docs\rescue.dwg' 'OneDrive stalled on this one'
    $script:CloudStates[$rescue] = 0
    Edit-TestState $lib { param($state) $state.LastEveningSweepUtc = [DateTime]::UtcNow.ToString('o'); $state.PendingPaths = @('docs\rescue.dwg'); $state.UnsyncedSince['docs\rescue.dwg'] = $script:Now.AddHours(-1).ToString('o') }
    $signal = Join-Path $env9.Root 'onedrive-stall.json'
    [IO.File]::WriteAllText($signal, '{}'); [IO.File]::SetLastWriteTimeUtc($signal, $script:Now)
    $script:uploaded = @{}; $script:sent = New-Object 'System.Collections.Generic.List[string]'
    function Get-RemoteItem { param($DriveId, $RelativePath) return $script:uploaded[$RelativePath] }
    function Send-CloudFile { param($DriveId, $RelativePath, $LocalPath, $RemoteItem, [switch]$ForceUploadSession, [switch]$CreateOnly)
        $script:sent.Add($RelativePath + '|' + [bool]$CreateOnly)
        $script:uploaded[$RelativePath] = [pscustomobject]@{ id = 'new'; name = (Split-Path -Leaf $RelativePath); eTag = '"new,1"'; size = (Get-Item -LiteralPath $LocalPath).Length; file = @{} }
        return $script:uploaded[$RelativePath] }
    function Invoke-CloudGraph { return $null }
    function Test-RemoteMatchesLocal { return $true }
    # The real engine, watched: what the supervisor asked of it for each path.
    function Invoke-CloudPathRepair {
        param($Config, [string]$RelativePath, [switch]$AutoCreateIfRemoteMissing, [switch]$DeferMissingRemote, [switch]$DeferCloudDownload, [switch]$NoStateSave, $KnownEntry)
        $script:Repairs.Add([pscustomobject]@{ Path = $RelativePath; AllowCreate = [bool]$AutoCreateIfRemoteMissing; DeferMissing = [bool]$DeferMissingRemote })
        return (& $script:RealRepair @PSBoundParameters)
    }
    # Cycle 1: the in-sync file with no cloud copy waits; the stalled one is rescued with a create.
    $script:Feed[$lib.DriveId] = @(@{ Tracked = @('docs\tracked-gone.dwg'); Untracked = @(New-TestItem 'cloud\placeholder.dwg' 'rp' ([DateTime]::UtcNow)) })
    $report = Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env9.Root
    $state = Read-CloudState -Path $lib.StatePath
    Assert (@($script:sent | Where-Object { $_ -like 'docs\gone.dwg|*' -or $_ -like 'docs\tracked-gone.dwg|*' }).Count -eq 0) 'A file deleted in SharePoint was uploaded again.'
    Assert (@($state.PendingPaths) -contains 'docs\gone.dwg' -and (Read-LibraryCloudMissing $lib.Folder).Since.ContainsKey('docs\gone.dwg')) 'The waiting file left the queue or has no timer.'
    Assert (@($state.ReviewPaths) -notcontains 'docs\tracked-gone.dwg' -and @($state.PendingPaths) -contains 'docs\tracked-gone.dwg' -and (Read-LibraryCloudMissing $lib.Folder).Since.ContainsKey('docs\tracked-gone.dwg') -and $state.Files.ContainsKey('docs\tracked-gone.dwg')) "A tracked file whose cloud copy is gone did not wait 24 hours for OneDrive (A5): review '$(@($state.ReviewPaths) -join ',')'."
    Assert (($script:sent -join ',') -eq 'docs\rescue.dwg|True') "The stall rescue did not create the file once ($($script:sent -join ','))."
    $rescueRepair = @($script:Repairs | Where-Object { $_.Path -eq 'docs\rescue.dwg' })[0]
    $goneRepair = @($script:Repairs | Where-Object { $_.Path -eq 'docs\gone.dwg' })[0]
    Assert ($rescueRepair.AllowCreate -and -not $goneRepair.AllowCreate -and $goneRepair.DeferMissing) 'AllowCreate was not limited to the stall rescue.'
    # A normal cycle reads one page with the sink and keeps the untracked cloud change in awaiting.json.
    Assert ($script:FeedCalls[-1].MaxPages -eq 1 -and $script:FeedCalls[-1].Sink -and -not $script:FeedCalls[-1].Drain) 'A normal cycle did not read one page with the sink.'
    Assert (@(Read-LibraryJson (Join-Path $lib.Folder 'awaiting.json')).Path -contains 'cloud\placeholder.dwg') 'A normal cycle did not feed awaiting.json.'
    # An hour later: still waiting, without asking the cloud again.
    $repairs = $script:Repairs.Count
    $script:Now = $script:Start.AddHours(1)
    [void](Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env9.Root)
    Assert ($script:Repairs.Count -eq $repairs -and @((Read-CloudState -Path $lib.StatePath).PendingPaths) -contains 'docs\gone.dwg') 'The waiting file was handed to a worker again within 24 hours.'
    # After 24 hours: to review, still not uploaded.
    $script:Now = $script:Start.AddHours(25)
    [void](Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env9.Root)
    $state = Read-CloudState -Path $lib.StatePath
    Assert (@($state.ReviewPaths) -contains 'docs\gone.dwg' -and [string]$state.ReviewReasons['docs\gone.dwg'] -match 'no verified baseline') 'After 24 hours the file did not go to review.'
    Assert (@($state.ReviewPaths) -contains 'docs\tracked-gone.dwg' -and [string]$state.ReviewReasons['docs\tracked-gone.dwg'] -match 'deleted independently' -and @($script:sent | Where-Object { $_ -like 'docs\tracked-gone.dwg|*' }).Count -eq 0) 'After 24 hours the tracked file did not go to review, or it was uploaded.'
    Assert (@($script:sent | Where-Object { $_ -like 'docs\gone.dwg|*' }).Count -eq 0 -and -not (Read-LibraryCloudMissing $lib.Folder).Since.ContainsKey('docs\gone.dwg')) 'The reviewed file was uploaded or kept its timer.'
    Reset-TestDoubles
    $script:Passed.Add('S1 with the real hand-off and worker; normal cycle feeds awaiting.json')
}

# ---- 10. awaiting.json: feed and prune rules, placeholders and deleted items -------------------
& {
    $env10 = New-TestEnv
    $lib = $env10.Lib
    $DataRoot = $env10.Root
    $target = [pscustomobject]@{ SourceRoot = $lib.Source; DriveId = $lib.DriveId; LibraryWebUrl = $lib.Mapping.LibraryWebUrl }
    $script:LibrarySyncOptions = Get-LibrarySyncOptions   # as a cycle sets it: lock and temp files are excluded
    $cloudTime = [DateTime]::UtcNow.AddHours(-1)
    # Applied means the cloud size (New-TestItem: 10 bytes) and the cloud time within 2 seconds.
    $cloudText = 'ten bytes!'
    $current = Add-TestFile $lib 'p\current.dwg' $cloudText; [IO.File]::SetLastWriteTimeUtc($current, $cloudTime)
    $old = Add-TestFile $lib 'p\old.dwg' $cloudText; [IO.File]::SetLastWriteTimeUtc($old, $cloudTime.AddHours(-5))
    # An online-only placeholder: offline attribute, and no one may open it (proves metadata only).
    $placeholder = Add-TestFile $lib 'p\placeholder.dwg' $cloudText
    [IO.File]::SetLastWriteTimeUtc($placeholder, $cloudTime)
    [IO.File]::SetAttributes($placeholder, [IO.FileAttributes]::Offline)
    $awaiting = Read-LibraryAwaiting $lib.Folder
    $lock = [IO.File]::Open($placeholder, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::None)
    try {
        $items = @(
            (New-TestItem 'p\current.dwg' 'c' $cloudTime), (New-TestItem 'p\placeholder.dwg' 'ph' $cloudTime.AddSeconds(1)),
            (New-TestItem 'p\old.dwg' 'o' $cloudTime), (New-TestItem 'p\missing.dwg' 'm' $cloudTime),
            (New-TestItem 'p\~$lock.docx' 'l' $cloudTime), (New-TestItem 'p\cache.tmp' 't' $cloudTime), (New-TestItem 'p\noid.dwg' '' $cloudTime))
        Assert (Add-LibraryAwaitingItems -Target $target -Awaiting $awaiting -Items $items -NowUtc $script:Now) 'Nothing was added to awaiting.'
    } finally { $lock.Dispose() }
    Assert (($awaiting.Keys | Sort-Object) -join ',' -ceq 'm,o,path:p\noid.dwg') "Awaiting holds $(($awaiting.Keys | Sort-Object) -join ',')."
    # Upsert keeps the first sighting; a rename moves the entry; a deleted item removes it.
    $later = $script:Now.AddHours(1)
    [void](Add-LibraryAwaitingItems -Target $target -Awaiting $awaiting -Items @(New-TestItem 'p\renamed.dwg' 'm' $cloudTime) -NowUtc $later)
    Assert ($awaiting['m'].Path -eq 'p\renamed.dwg' -and $awaiting['m'].FirstSeenUtc -eq $script:Now.ToString('o')) 'A changed item lost its first sighting.'
    [void](Add-LibraryAwaitingItems -Target $target -Awaiting $awaiting -Items @(New-TestItem '' 'm' $cloudTime -Deleted) -NowUtc $later)
    Assert (-not $awaiting.ContainsKey('m')) 'A deleted item stayed in awaiting.'
    Save-LibraryAwaiting $lib.Folder $awaiting
    $saved = @(Read-LibraryJson (Join-Path $lib.Folder 'awaiting.json'))
    Assert ($saved.Count -eq 2 -and ($saved[0].PSObject.Properties.Name -join ',') -eq 'Path,RemoteId,Size,LastModifiedUtc,FirstSeenUtc,Deleted') 'awaiting.json is not a list of {Path, RemoteId, Size, LastModifiedUtc, FirstSeenUtc, Deleted}.'
    # Prune: OneDrive applied the change (cloud size and write time), or the path is ignored now.
    $awaiting = Read-LibraryAwaiting $lib.Folder
    [IO.File]::SetLastWriteTimeUtc($old, $cloudTime)
    Assert ((Update-LibraryAwaiting -Target $target -Folder $lib.Folder -Awaiting $awaiting -MaxSeconds 0) -and ($awaiting.Keys -join ',') -ceq 'path:p\noid.dwg') 'An applied change was not pruned.'
    # The feed does not always know the cloud time (MinValue): then the cloud size is enough.
    $unknown = [DateTime]::MinValue
    [void](Add-LibraryAwaitingItems -Target $target -Awaiting $awaiting -Items @((New-TestItem 'p\current.dwg' 'u1' $unknown), (New-TestItem 'p\later.dwg' 'u2' $unknown)) -NowUtc $script:Now)
    Assert (-not $awaiting.ContainsKey('u1') -and $awaiting.ContainsKey('u2')) 'An item with an unknown cloud time was judged wrongly.'
    Save-LibraryAwaiting $lib.Folder $awaiting
    $awaiting = Read-LibraryAwaiting $lib.Folder
    [void](Add-TestFile $lib 'p\later.dwg' $cloudText)
    Assert ((Update-LibraryAwaiting -Target $target -Folder $lib.Folder -Awaiting $awaiting -MaxSeconds 0) -and -not $awaiting.ContainsKey('u2')) 'An applied item with an unknown cloud time was not pruned.'
    [IO.File]::SetAttributes($placeholder, [IO.FileAttributes]::Normal)
    Reset-TestDoubles
    $script:Passed.Add('awaiting.json feed, prune, placeholders, deleted items')
}

# ---- 11. S2 and S6: the scan's own copy, its result, and its cursor saved after the merge ------
& {
    $env11 = New-TestEnv
    $lib = $env11.Lib
    $DataRoot = $env11.Root
    foreach ($i in 1..50) { [void](Add-TestFile $lib "s\f$i.txt") }
    $target = [pscustomobject]@{ SourceRoot = $lib.Source; DriveId = $lib.DriveId }
    $files = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($i in 1..8000) { $files["t\missing$i.txt"] = @{ Signature = '1|1'; ETag = 'e' } }
    # The scan pool copies the supervisor's own functions only, so it would get no cloud-state
    # helper while the stub replaces it (the scan runs with Stop): the real one while it is made.
    $stub = ${function:Get-LibraryCloudFilesState}
    ${function:Get-LibraryCloudFilesState} = $script:RealCloudFilesState
    Start-LibraryBackgroundScan -Target $target -Folder $lib.Folder -Files $files -Seconds 60
    ${function:Get-LibraryCloudFilesState} = $stub
    # The cycle removes and re-adds tracked entries for the whole life of the scan (audit repro-scan-race2).
    $changes = 0; $keys = @($files.Keys)
    while (-not $script:LibraryScanJobs[$lib.Folder].Handle.IsCompleted) { $key = $keys[$changes % $keys.Count]; $value = $files[$key]; $files.Remove($key); $files[$key] = $value; $changes++; if ($changes % 200 -eq 0) { Start-Sleep -Milliseconds 5 } }
    $result = Receive-LibraryBackgroundScan -Folder $lib.Folder
    Assert ($changes -gt 0 -and $null -ne $result -and $result.KnownComplete -and $result.KnownChecked -eq 8000) "The scan failed or skipped the tracked check while the map changed ($changes changes)."
    Assert (-not (Test-Path -LiteralPath (Join-Path $lib.Folder 'scan.json'))) 'The scan saved its cursor before the cycle merged its finds.'
    # A failed scan returns nothing and the full tracked check stays owed.
    $gone = [pscustomobject]@{ SourceRoot = (Join-Path $lib.Source 'no-such-root'); DriveId = $lib.DriveId }
    $failedFolder = Join-Path $env11.Root 'failed-scan'
    New-Item -ItemType Directory -Force -Path $failedFolder | Out-Null
    Start-LibraryBackgroundScan -Target $gone -Folder $failedFolder -Files $files -Seconds 5
    while (-not $script:LibraryScanJobs[$failedFolder].Handle.IsCompleted) { Start-Sleep -Milliseconds 100 }
    Assert ($null -eq (Receive-LibraryBackgroundScan -Folder $failedFolder) -and (Get-LibraryKnownBudget $failedFolder) -eq -1) 'A failed scan marked the full tracked check done.'
    # S6: a cycle that stops before its state is saved leaves the scan cursor where it was.
    $script:failSave = $true
    function Save-CloudState { param($State, [string]$Path = $StatePath) if ($script:failSave -and @($State.PendingPaths) -contains 's\f1.txt') { throw 'power cut' }; Write-CloudJsonFile -Value $State -Path $Path -Depth 8 -Stream }
    $report = Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env11.Root
    Assert ($report.Status -eq 'Blocked' -and -not (Test-Path -LiteralPath (Join-Path $lib.Folder 'scan.json'))) 'The scan cursor moved past finds that were never saved.'
    $script:failSave = $false
    # A scan that did not finish the full tracked check leaves it owed.
    $script:realSweep = ${function:Get-LibraryLocalChangedPaths}
    function Get-LibraryLocalChangedPaths { $result = & $script:realSweep @args; $result.KnownComplete = $false; $result }
    [void](Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env11.Root)
    Assert ((Get-LibraryKnownBudget $lib.Folder) -eq -1) 'An unfinished tracked check was marked done.'
    Remove-Item -Path Function:\Get-LibraryLocalChangedPaths
    [void](Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env11.Root)
    Assert ((Test-Path -LiteralPath (Join-Path $lib.Folder 'scan.json')) -and @((Read-CloudState -Path $lib.StatePath).Files.Keys) -contains 's\f1.txt') 'The next cycle did not find and save what the stopped one lost.'
    Assert ((Get-LibraryKnownBudget $lib.Folder) -eq 1000) 'A finished full tracked check was not marked done.'
    Reset-TestDoubles
    $script:Passed.Add('S2 scan copy and failed scan, S6 cursor after merge')
}

# ---- 12. S3, S4 inside the cycle, S13 ------------------------------------------------------------
& {
    $env12 = New-TestEnv
    $lib = $env12.Lib
    $DataRoot = $env12.Root
    # S3: the ignore fingerprint is kept in the library folder, so a restart checks only the queue.
    $script:LibrarySyncOptions = Get-LibrarySyncOptions; $script:LibraryUserIgnored = $null
    $state = @{ Files = @{ 'a\x.tmp' = @{} }; PendingPaths = @(); ReviewPaths = @(); ReviewReasons = @{} }
    Assert ((Clear-LibraryIgnoredPaths -State $state -Folder $lib.Folder) -eq 1) 'The first check did not cover the tracked files.'
    Save-LibraryIgnoreFingerprint -Folder $lib.Folder
    $state.Files['b\y.tmp'] = @{}
    Assert ((Clear-LibraryIgnoredPaths -State $state -Folder $lib.Folder) -eq 0) 'A restart with the same lists checked every tracked file again.'
    $script:LibraryUserIgnored = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    [void]$script:LibraryUserIgnored.Add('c\z.dwg')
    Assert ((Clear-LibraryIgnoredPaths -State $state -Folder $lib.Folder) -eq 1) 'A changed ignore list did not check the tracked files.'
    $script:LibraryUserIgnored = $null
    # S4: the folder scan and the hand-off decisions stop within 1,000 on the stop file.
    foreach ($i in 1..2500) { [void](Add-TestFile $lib "many\f$i.txt") }
    [IO.File]::WriteAllText((Join-Path $env12.Root 'supervisor.stop'), 'operator')
    $scan = New-LibraryScanState -SourceRoot $lib.Source
    $sweep = Get-LibraryLocalChangedPaths -Target ([pscustomobject]@{ SourceRoot = $lib.Source }) -Files @{} -Scan $scan -MaxEntries 100000 -MaxSeconds 60 -KnownBudget -1
    Assert ($sweep.Entries -eq 1000 -and -not $sweep.TreeComplete) "The scan went on for $($sweep.Entries) entries after the stop file appeared."
    $queue = @{ Files = @{}; PendingPaths = @(1..2500 | ForEach-Object { "gone\f$_.txt" }); ReviewPaths = @(); ReviewReasons = @{}; HandoffSince = @{}; UnsyncedSince = @{} }
    $selection = Select-LibraryWork -Target ([pscustomobject]@{ SourceRoot = $lib.Source }) -State $queue -Options (Get-LibrarySyncOptions) -Forced
    Assert ($selection.Stopped -and $queue.HandoffSince.Count -eq 999) "The hand-off decisions went on after the stop file ($($queue.HandoffSince.Count))."
    Remove-Item -LiteralPath (Join-Path $env12.Root 'supervisor.stop')
    # S13: the pull journal is settled for every library before the first cycle, and logged.
    Save-LibraryJson ([pscustomobject]@{ DriveId = $lib.DriveId; SourceRoot = $lib.Source }) (Join-Path $lib.Folder 'config.json')
    $script:order = New-Object 'System.Collections.Generic.List[string]'
    function Get-SyncMappings { return $env12.Mappings }
    function Invoke-LibraryCycle { param($Mapping, $Root, [switch]$CheckWrite) $script:order.Add('cycle'); return [pscustomobject]@{ Id = $Mapping.Id; Status = 'Monitoring' } }
    function Repair-CloudInterruptedPulls { param($Config, $DataFolder) $script:order.Add('pulls:' + $Config.DriveId); return [pscustomobject]@{ Settled = 1; PartialsDeleted = 1; Restored = 1; MovedToRecovery = 0; Running = 0; Kept = 0 } }
    [void](Invoke-LibrarySupervisor -Root $env12.Root -Once)
    Assert (($script:order -join ',') -eq ('pulls:' + $lib.DriveId + ',cycle')) "Start order was $($script:order -join ',')."
    Assert ([IO.File]::ReadAllText((Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup.log')) -match 'PULL-JOURNAL Library a: Settled 1, PartialsDeleted 1, Restored 1\r?\n') 'What the pull journal settled was not logged.'
    Reset-TestDoubles
    $script:Passed.Add('S3 persisted fingerprint, S4 stop inside scan and decisions, S13 pull journal at start')
}

# ---- 13. Pauses and the day's run: contracts 1, 2 and 3 (A1) ------------------------------------
& {
    # A pause that appears after the loop's own stop check (during event ingestion) starts no
    # run, and waiting for it does not use up the day.
    $env13 = New-TestEnv
    $DataRoot = $env13.Root
    $marker = Join-Path $env13.Root 'forced-sync-schedule.json'
    Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = '20261210-0500' }) $marker
    [void](Add-TestFile $env13.Lib 'docs\c1.txt')
    $stopFile = Join-Path $env13.Root 'supervisor.stop'
    foreach ($pause in 'interactive 4242 2026-12-10T22:29:00Z', 'operator 2026-12-10T22:29:00Z') {
        [IO.File]::WriteAllText($stopFile, $pause)
        Invoke-LibraryForcedSyncCheck -Mappings $env13.Mappings -Root $env13.Root
        Assert (-not (Test-Path -LiteralPath (Join-Path $env13.Root 'forced-sync.json')) -and $script:FeedCalls.Count -eq 0) "A run started while sync was paused ($pause)."
        Assert ((Read-LibraryJson $marker).LastScheduledRunId -eq '20261210-0500') "Waiting for the pause ($pause) used up the day."
    }
    Remove-Item -LiteralPath $stopFile
    Invoke-LibraryForcedSyncCheck -Mappings $env13.Mappings -Root $env13.Root
    $record = Read-TestRecord $env13
    Assert ($record.RunId -eq '20261211-0500' -and $record.Trigger -eq 'Schedule' -and $record.Status -eq 'Completed') "After the pause the day's run did not run: $($record.RunId) $($record.Status) $($record.Summary)"
    Reset-TestDoubles

    # An interactive pause ends the run Incomplete without using up the day: when it lifts before
    # the deadline, '<RunId>-2' continues it (Trigger Resume, same due time and deadline), then '-3'.
    $env13 = New-TestEnv
    $DataRoot = $env13.Root
    foreach ($i in 1..3) { [void](Add-TestFile $env13.Lib "docs\i$i.txt") }
    $stopFile = Join-Path $env13.Root 'supervisor.stop'
    $script:pauses = 2
    $script:RepairHook = [scriptblock]::Create("param(`$Path) if (`$script:pauses -gt 0) { `$script:pauses--; [IO.File]::WriteAllText('$stopFile', 'interactive 4242 2026-12-10T22:31:00Z') }; return `$null")
    $paused = Invoke-TestForcedRun $env13
    Assert ($paused.Status -eq 'Incomplete' -and $paused.Summary -match 'paused for a manual action' -and $paused.StopReason -eq 'Interactive' -and $script:Repairs.Count -eq 1) "Interactive pause: $($paused.Status)/$($paused.StopReason) after $($script:Repairs.Count) transfers: $($paused.Summary)"
    Invoke-LibraryForcedSyncCheck -Mappings $env13.Mappings -Root $env13.Root
    Assert ((Read-TestRecord $env13).RunId -eq $paused.RunId) 'A continuation started while sync was still paused.'
    $runs = New-Object 'System.Collections.Generic.List[object]'
    foreach ($round in 2, 3) {
        Remove-Item -LiteralPath $stopFile -ErrorAction SilentlyContinue   # absent when no continuation ran
        $script:Now = $script:Now.AddMinutes(5)
        Invoke-LibraryForcedSyncCheck -Mappings $env13.Mappings -Root $env13.Root
        $runs.Add((Read-TestRecord $env13))
    }
    $second = $runs[0]; $third = $runs[1]
    Assert ($second.RunId -eq ($paused.RunId + '-2') -and $second.Trigger -eq 'Resume' -and $second.DeadlineUtc -eq $paused.DeadlineUtc -and $second.DueLocal -eq $paused.DueLocal -and $second.Status -eq 'Incomplete' -and $second.StopReason -eq 'Interactive') "First continuation: $($second.RunId) $($second.Trigger) $($second.Status) deadline $($second.DeadlineUtc) (paused run: $($paused.DeadlineUtc))."
    Assert ($third.RunId -eq ($paused.RunId + '-3') -and $third.Trigger -eq 'Resume' -and $third.DeadlineUtc -eq $paused.DeadlineUtc -and $third.Status -eq 'Completed') "Second continuation: $($third.RunId) $($third.Status): $($third.Summary)"
    Assert ($script:Repairs.Count -eq 3 -and @($script:Repairs | ForEach-Object { $_.Path } | Sort-Object -Unique).Count -eq 3) "The continuations transferred $($script:Repairs.Count) times for 3 files."
    Invoke-LibraryForcedSyncCheck -Mappings $env13.Mappings -Root $env13.Root
    Assert ((Read-TestRecord $env13).RunId -eq $third.RunId) 'The day ran again after its continuation completed.'
    Reset-TestDoubles

    # No continuation after the deadline, and none after an operator pause: the operator meant it.
    foreach ($case in 'deadline', 'operator') {
        $env13 = New-TestEnv
        $DataRoot = $env13.Root
        [void](Add-TestFile $env13.Lib 'docs\x1.txt'); [void](Add-TestFile $env13.Lib 'docs\x2.txt')
        $stopFile = Join-Path $env13.Root 'supervisor.stop'
        $pauseText = if ($case -eq 'operator') { 'operator 2026-12-10T22:31:00Z' } else { 'interactive 4242 2026-12-10T22:31:00Z' }
        $script:RepairHook = [scriptblock]::Create("param(`$Path) [IO.File]::WriteAllText('$stopFile', '$pauseText'); return `$null")
        $paused = Invoke-TestForcedRun $env13
        $reason = if ($case -eq 'operator') { 'Paused' } else { 'Interactive' }
        Assert ($paused.Status -eq 'Incomplete' -and $paused.StopReason -eq $reason) "$case`: the paused run is $($paused.Status)/$($paused.StopReason)."
        Remove-Item -LiteralPath $stopFile
        $script:Now = if ($case -eq 'deadline') { (ConvertTo-LibraryUtc $paused.DeadlineUtc).AddMinutes(1) } else { $script:Now.AddMinutes(5) }
        Invoke-LibraryForcedSyncCheck -Mappings $env13.Mappings -Root $env13.Root
        Assert ((Read-TestRecord $env13).RunId -eq $paused.RunId -and $script:Repairs.Count -eq 1) "A run paused ($case) was continued."
        Reset-TestDoubles
    }
    $script:Passed.Add('no start while paused, continuation after a manual action, none after the operator or the deadline (A1)')
}

# ---- 14. A request made before the run started was satisfied by it (A7); config.json (A11) ----
& {
    $env14 = New-TestEnv
    $DataRoot = $env14.Root
    [void](Add-TestFile $env14.Lib 'docs\r1.txt')
    $requestFile = Join-Path $env14.Root 'forced-sync.request'
    # The dashboard read the record before the run started and wrote its request just after the
    # run had removed the old one.
    $script:RepairHook = [scriptblock]::Create("param(`$Path) [IO.File]::WriteAllText('$requestFile', '{""RequestedUtc"":""2026-12-10T22:29:59Z"",""RequestedBy"":""dashboard""}'); return `$null")
    $first = Invoke-TestForcedRun $env14
    Assert ($first.Status -eq 'Completed' -and -not (Test-Path -LiteralPath $requestFile)) 'A request made before the run started was left for a second run (A7).'
    Invoke-LibraryForcedSyncCheck -Mappings $env14.Mappings -Root $env14.Root
    Assert ((Read-TestRecord $env14).RunId -eq $first.RunId) 'A second full run started for a request the first one satisfied.'
    # A request made after the run started is a new one: it runs next.
    [void](Add-TestFile $env14.Lib 'docs\r2.txt')
    $script:RepairHook = [scriptblock]::Create("param(`$Path) [IO.File]::WriteAllText('$requestFile', '{""RequestedUtc"":""2026-12-10T22:40:00Z"",""RequestedBy"":""dashboard""}'); return `$null")
    $script:Now = $script:Start.AddMinutes(5)
    $second = Invoke-TestForcedRun $env14
    Assert (Test-Path -LiteralPath $requestFile) 'A request made during the run was dropped.'
    $script:RepairHook = $null
    $script:Now = $script:Start.AddMinutes(15)
    Invoke-LibraryForcedSyncCheck -Mappings $env14.Mappings -Root $env14.Root
    Assert ((Read-TestRecord $env14).RunId -ne $second.RunId -and -not (Test-Path -LiteralPath $requestFile)) 'A request made during the run did not start the next run.'
    Reset-TestDoubles

    # A11: config.json missing, empty or half written keeps the last good settings; a first start
    # without a readable one uses the defaults. Both are logged.
    $env14 = New-TestEnv
    $DataRoot = $env14.Root
    $configPath = Join-Path (Split-Path -Parent $env14.Root) 'config.json'
    $log = Join-Path $env14.Root 'supervisor-error.log'
    Remove-Item -LiteralPath $configPath
    $defaults = Get-LibrarySyncOptions
    Assert ($defaults.ForcedSyncEnabled -and $defaults.ForcedSyncTime -eq '05:00' -and [IO.File]::Exists($log) -and [IO.File]::ReadAllText($log) -match 'config\.json') 'A first start without config.json did not use the defaults and say so.'
    Save-LibraryJson ([pscustomobject]@{ ForcedSyncEnabled = $false; ForcedSyncTime = '06:30'; HandoffMinutes = 10; TransferThreads = 1 }) $configPath
    $good = Get-LibrarySyncOptions
    Assert (-not $good.ForcedSyncEnabled -and $good.ForcedSyncTime -eq '06:30') 'config.json was not read.'
    $good.ForcedSyncTime = '07:00'   # a caller changing its copy does not change the kept settings
    foreach ($broken in 'missing', 'empty', 'half written') {
        switch ($broken) {
            'missing' { Remove-Item -LiteralPath $configPath }
            'empty' { [IO.File]::WriteAllText($configPath, '') }
            'half written' { [IO.File]::WriteAllText($configPath, '{"ForcedSyncEnabled": fal') }
        }
        $options = Get-LibrarySyncOptions
        Assert (-not $options.ForcedSyncEnabled -and $options.ForcedSyncTime -eq '06:30') "A $broken config.json brought back the defaults (forced sync on at 05:00)."
    }
    Assert ([IO.File]::ReadAllText($log) -match 'last good') 'An unreadable config.json was not logged.'
    # The supervisor's check at 05:30 with config.json half written: forced sync stays off.
    Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = '20261210-0500' }) (Join-Path $env14.Root 'forced-sync-schedule.json')
    Invoke-LibraryForcedSyncCheck -Mappings $env14.Mappings -Root $env14.Root
    Assert (-not (Test-Path -LiteralPath (Join-Path $env14.Root 'forced-sync.json'))) 'A forced sync that is off ran while config.json was being saved.'
    Reset-TestDoubles
    $script:Passed.Add('request satisfied by its run (A7), unreadable config.json keeps the last good settings (A11)')
}

# ---- 15. awaiting.json: stale after 24 hours (A2); a cloud deletion waits for the local file (A10) ---
& {
    $script:settleWaits = 0
    function Wait-LibraryForcedSettle { param($Seconds) $script:settleWaits++; $script:Now = $script:Now.AddMinutes(6) }
    # An entry OneDrive never applies (its folder was renamed in SharePoint first) stops holding
    # the run after 24 hours: Completed, StaleAwaiting 1, still listed, and Settle does not wait.
    $env15 = New-TestEnv -SettleMinutes 30
    $lib = $env15.Lib
    $DataRoot = $env15.Root
    $old = [pscustomobject]@{ Path = 'A\x.dwg'; RemoteId = 'item-x'; Size = 10; LastModifiedUtc = $script:Now.AddHours(-26).ToString('o'); FirstSeenUtc = $script:Now.AddHours(-25).ToString('o'); Deleted = $false }
    Save-LibraryJson @($old) (Join-Path $lib.Folder 'awaiting.json') -Stream
    $record = Invoke-TestForcedRun $env15
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Completed' -and $entry.CloudNotApplied -eq 0 -and $entry.StaleAwaiting -eq 1 -and @($entry.NotAppliedPaths) -contains 'A\x.dwg' -and $script:settleWaits -eq 0) "Stale entry (A2): $($record.Status), not applied $($entry.CloudNotApplied), stale $($entry.StaleAwaiting), settle waits $($script:settleWaits): $($record.Summary)"
    Assert ($record.Summary -match '1 cloud change has not been applied by OneDrive for over 24 hours') "Summary: $($record.Summary)"
    # A fresh entry beside it still holds the run.
    $fresh = [pscustomobject]@{ Path = 'A\y.dwg'; RemoteId = 'item-y'; Size = 10; LastModifiedUtc = $script:Now.AddHours(-2).ToString('o'); FirstSeenUtc = $script:Now.AddHours(-1).ToString('o'); Deleted = $false }
    Save-LibraryJson @($old, $fresh) (Join-Path $lib.Folder 'awaiting.json') -Stream
    $script:settleWaits = 0
    $record = Invoke-TestForcedRun $env15
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Incomplete' -and $entry.CloudNotApplied -eq 1 -and $entry.StaleAwaiting -eq 1 -and $record.Summary -match '1 cloud change is not yet applied' -and $script:settleWaits -eq 5) "Fresh and stale: $($record.Status), not applied $($entry.CloudNotApplied), stale $($entry.StaleAwaiting), waits $($script:settleWaits): $($record.Summary)"
    Reset-TestDoubles

    # A10: an untracked file changed in the cloud and then deleted there, while its older copy is
    # still on the share (an online-only placeholder): the run waits until OneDrive removes it.
    $env15 = New-TestEnv
    $lib = $env15.Lib
    $DataRoot = $env15.Root
    $local = Add-TestFile $lib 'docs\old-copy.dwg'
    [IO.File]::SetLastWriteTimeUtc($local, [DateTime]::UtcNow.AddDays(-3))
    [IO.File]::SetAttributes($local, [IO.FileAttributes]::Offline)
    $cloudTime = [DateTime]::UtcNow.AddDays(-1)
    $script:Feed[$lib.DriveId] = @(
        @{ Tracked = @(); Untracked = @(New-TestItem 'docs\old-copy.dwg' 'od' $cloudTime) },
        @{ Tracked = @(); Untracked = @(New-TestItem '' 'od' $cloudTime -Deleted) })
    $record = Invoke-TestForcedRun $env15
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Incomplete' -and $entry.CloudNotApplied -eq 1 -and @($entry.NotAppliedPaths) -contains 'docs\old-copy.dwg') "A cloud deletion OneDrive has not applied let the run complete (A10): $($record.Status), not applied $($entry.CloudNotApplied): $($record.Summary)"
    [IO.File]::SetAttributes($local, [IO.FileAttributes]::Normal)
    [IO.File]::Delete($local)
    $record = Invoke-TestForcedRun $env15
    Assert ($record.Status -eq 'Completed' -and @($record.Libraries)[0].CloudNotApplied -eq 0) "Once OneDrive removed the local file the run did not complete: $($record.Summary)"
    Reset-TestDoubles
    $script:Passed.Add('stale awaiting entries (A2), cloud deletions wait for the local file (A10)')
}

# ---- 16. The cloud change drain: awaiting saved before the cursor (A3), unresolved changes (A4) ---
& {
    # A4: changes whose folder could not be read leave the drain incomplete; the report says how many.
    $env16 = New-TestEnv
    $DataRoot = $env16.Root
    $script:Feed[$env16.Lib.DriveId] = @(@{ Tracked = @(); Untracked = @(); Unresolved = 2 })
    $record = Invoke-TestForcedRun $env16
    $entry = @($record.Libraries)[0]
    Assert ($record.Status -eq 'Incomplete' -and -not $entry.DeltaComplete -and $entry.CloudUnresolved -eq 2 -and $entry.Error -match '2 cloud changes' -and $record.Summary -match '2 cloud changes could not be matched to a local path') "Unresolved changes (A4): $($record.Status), delta complete $($entry.DeltaComplete), error '$($entry.Error)': $($record.Summary)"
    Reset-TestDoubles

    # A3, with the real engine: Graph fails on page 3. The cursor stays after page 2 and
    # awaiting.json holds the untracked changes of pages 1 and 2. Every save of the cursor,
    # at a checkpoint or on the failure, finds the entries of the pages it covers on disk first.
    $env16 = New-TestEnv
    $lib = $env16.Lib
    $DataRoot = $env16.Root
    Edit-TestState $lib { param($state) $state.RemoteDeltaLink = 'https://graph.invalid/page1' }
    function Get-CloudRemoteChangedPaths { & $script:RealChangedPaths @args }
    function Invoke-CloudGraph {
        param([string]$Method, [string]$Uri, $Body, $Headers, $InputFilePath, $OutputFilePath, $MaxAttempts, [scriptblock]$ShouldStop)
        if ($Uri -like '*page3') { throw 'HTTP 403 Forbidden (simulated)' }
        $n = if ($Uri -like '*page2') { 2 } else { 1 }
        $items = @(foreach ($k in 1, 2) { [pscustomobject]@{ id = "f$n$k"; name = "new$n$k.dwg"; eTag = 'e'; size = 10; file = @{}
            parentReference = [pscustomobject]@{ id = 'folder-a'; path = '/drives/d/root:/A' }; lastModifiedDateTime = '2026-12-10T21:00:00Z' } })
        return [pscustomobject]@{ value = $items; '@odata.nextLink' = ('https://graph.invalid/page' + ($n + 1)) }
    }
    $awaitingFile = Join-Path $lib.Folder 'awaiting.json'
    $script:cursorSaves = New-Object 'System.Collections.Generic.List[object]'
    function Save-CloudState {
        param($State, [string]$Path = $StatePath)
        $onDisk = if ([IO.File]::Exists($awaitingFile)) { @(Read-LibraryJson $awaitingFile).Count } else { 0 }
        $script:cursorSaves.Add([pscustomobject]@{ Next = [string]$State.RemoteDeltaNextLink; Awaiting = $onDisk })
        Write-CloudJsonFile -Value $State -Path $Path -Depth 8 -Stream
    }
    $script:ForcedSyncCheckpointSeconds = 0
    try { $record = Invoke-TestForcedRun $env16 } finally { $script:ForcedSyncCheckpointSeconds = 60 }
    $saved = Read-CloudState -Path $lib.StatePath
    $awaiting = @(Read-LibraryJson $awaitingFile)
    Assert ($saved.RemoteDeltaNextLink -eq 'https://graph.invalid/page3' -and $awaiting.Count -eq 4 -and @($record.Libraries)[0].Status -eq 'Blocked') "After a Graph failure the cursor is at '$($saved.RemoteDeltaNextLink)' and awaiting.json holds $($awaiting.Count) of 4 changes (A3)."
    $covered = @{ 'https://graph.invalid/page2' = 2; 'https://graph.invalid/page3' = 4 }
    $checked = 0
    foreach ($save in $script:cursorSaves) {
        if (-not $covered.ContainsKey($save.Next)) { continue }
        $checked++
        Assert ($save.Awaiting -ge $covered[$save.Next]) "The cursor $($save.Next) was saved while awaiting.json held $($save.Awaiting) of its $($covered[$save.Next]) entries."
    }
    Assert ($checked -ge 3) "The drain saved its cursor $checked times; a checkpoint after each page and one on the failure were expected."
    Reset-TestDoubles
    $script:Passed.Add('awaiting saved before every cursor save (A3), unresolved cloud changes reported (A4)')
}

# ---- 17. The 24-hour cloud-missing wait survives a transient error (A9) --------------------------
& {
    $env17 = New-TestEnv
    $lib = $env17.Lib
    $DataRoot = $env17.Root
    [void](Add-TestFile $lib 'docs\gone.dwg')
    $since = $script:Now.AddHours(-25).ToString('o')
    Edit-TestState $lib { param($state) $state.PendingPaths = @('docs\gone.dwg') }
    Save-LibraryJson ([pscustomobject]@{ 'docs\gone.dwg' = $since }) (Join-Path $lib.Folder 'cloud-missing.json')
    $script:RepairHook = { param($Path, $Known, $DeferDownload, $Config) return (New-TestResult -Path $Path -Config $Config -Failure 'HTTP 503 from Graph') }
    [void](Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env17.Root)
    $timer = [string](Read-LibraryCloudMissing $lib.Folder).Since['docs\gone.dwg']
    Assert ($timer -eq $since) "A transient error restarted the 24-hour cloud-missing wait (A9): timer '$timer'."
    $script:RepairHook = $null
    [void]$script:CloudMissingPaths.Add('docs\gone.dwg')
    [void](Invoke-LibraryCycle -Mapping $lib.Mapping -Root $env17.Root)
    $state = Read-CloudState -Path $lib.StatePath
    Assert (@($state.ReviewPaths) -contains 'docs\gone.dwg' -and -not (Read-LibraryCloudMissing $lib.Folder).Since.ContainsKey('docs\gone.dwg') -and -not $script:Repairs[-1].DeferMissing) 'After the error the file did not go to review at the next try.'
    Reset-TestDoubles
    $script:Passed.Add('cloud-missing timer kept on a transient error (A9)')
}
}
finally {
    Get-ChildItem -Path $env:TEMP -Filter 'child-*.ps1' -ErrorAction SilentlyContinue | Out-Null
    try { [IO.Directory]::Delete('\\?\' + $script:TestRoot, $true) } catch { }
}
'PASS: forced sync and 1.8.0 cycle rules (' + ($script:Passed -join '; ') + '; no live data changed).'
