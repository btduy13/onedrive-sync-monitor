param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot), [string]$Only = '')
# Audit round 2, supervisor (MultiLibrarySync.ps1): FS-2, FS-3, FS-7, FS-8, FS-9, ST-1, ST-2, ST-3,
# ST-4, ST-6, P2, P3 and contracts 1, 2, 4, 5. Nothing here touches Graph, the real OneDrive client
# or the live data: LOCALAPPDATA and every data root point into a temporary folder, Graph calls
# are stubbed, and online-only placeholders are simulated with the Offline attribute.
# -Only <case prefix> runs the matching cases only. Each case prints PASS or FAIL; exit 1 on a FAIL.
$ErrorActionPreference = 'Stop'
# Dot-sourcing the supervisor sets its own parameters here ($SourceRoot among them).
$script:RepoRoot = $SourceRoot
$script:OnlyCase = $Only
$script:TestRoot = Join-Path $env:TEMP ('OdsmAudit2Sup-' + [guid]::NewGuid().ToString('N'))
$realMonitorFolder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OneDriveSyncMonitor'
$env:LOCALAPPDATA = Join-Path $script:TestRoot 'localappdata'
New-Item -ItemType Directory -Force -Path $env:LOCALAPPDATA | Out-Null
. (Join-Path $script:RepoRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly -DataRoot (Join-Path $script:TestRoot 'libraries')
if ((Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor') -ieq $realMonitorFolder -or $DataRoot.StartsWith($realMonitorFolder, [StringComparison]::OrdinalIgnoreCase)) { throw 'Refusing to run: the test points at the real OneDriveSyncMonitor folder.' }
[void](Get-LibraryCloudFilesState -Path $env:TEMP)   # load the native listing helper
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices; using Microsoft.Win32.SafeHandles;
public static class OdsmAudit2FileTime {
    [DllImport("kernel32.dll", SetLastError = true)] static extern bool SetFileTime(SafeFileHandle h, IntPtr c, IntPtr a, ref long w);
    public static void SetWrite(string path, long fileTime) {
        using (var f = new System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite)) {
            if (!SetFileTime(f.SafeFileHandle, IntPtr.Zero, IntPtr.Zero, ref fileTime)) throw new System.ComponentModel.Win32Exception();
        }
    }
}
'@

function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
$script:Failures = New-Object 'System.Collections.Generic.List[string]'
$script:Ran = 0
function Invoke-Case([string]$Name, [scriptblock]$Body) {
    if ($script:OnlyCase -and $Name -notlike ($script:OnlyCase + '*')) { return }
    $script:Ran++
    try { & $Body; "PASS: $Name" }
    catch { $script:Failures.Add($Name); "FAIL: $Name - $($_.Exception.Message)" }
}
function New-Fixture([string]$Name) {
    $path = Join-Path $script:TestRoot $Name
    [void][IO.Directory]::CreateDirectory($path)
    return $path
}
function Set-TestFile([string]$Path, [string]$Text = 'content') {
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $Path))
    [IO.File]::WriteAllText($Path, $Text)
    return $Path
}
function Set-DenyList([string]$Path) {
    # This account may no longer list the folder (an administrator or a security tool did it).
    $me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    & icacls $Path /deny "${me}:(OI)(CI)(RD,X)" /Q | Out-Null
    if ($LASTEXITCODE) { throw "icacls could not deny listing on the fixture folder ($LASTEXITCODE)." }
}
function Clear-DenyList([string]$Path) {
    $me = [Security.Principal.WindowsIdentity]::GetCurrent().Name
    & icacls $Path /remove:d $me /Q | Out-Null
}
function Reset-TransferPool {
    if ($script:LibraryTransferPool) { try { $script:LibraryTransferPool.Dispose() } catch { } }
    $script:LibraryTransferPool = $null; $script:LibraryTransferPoolSize = 0
}
# A transfer worker stub for the pool runspaces: they get only functions from files named like the
# engine or the supervisor, so the stub lives in such a file. It sleeps the seconds given in an
# environment variable (process-wide, so the pool threads see it) and reports what it ran with.
$script:StubFile = Join-Path (New-Fixture 'stub') 'Audit2Stub-OneDriveCloudBackup.ps1'
[IO.File]::WriteAllText($script:StubFile, @'
function Invoke-CloudPathRepair {
    param($Config, [string]$RelativePath, [switch]$AutoCreateIfRemoteMissing, [switch]$DeferMissingRemote, [switch]$DeferCloudDownload, [switch]$NoStateSave, $KnownEntry)
    $seconds = [int][Environment]::GetEnvironmentVariable('ODSM_AUDIT2_TRANSFER_SECONDS')
    if ($seconds -gt 0) { Start-Sleep -Seconds $seconds }
    [pscustomobject]@{ Pushed = 0; Pulled = 0; Adopted = 0; Deferred = 0; Failed = 0; Errors = @(); Path = $RelativePath; FileTracked = $false; FileEntry = $null
        Eap = [string]$ErrorActionPreference; Thread = [Threading.Thread]::CurrentThread.ManagedThreadId }
}
'@)

try {
# FS-2 (a). One file with a modified time outside DateTime's range must not hide its folder: the
#     time is clamped per entry and every file of the folder (and its subfolder) is found.
Invoke-Case 'FS-2 bad file time' {
    $root = New-Fixture 'fs2-time\Design - Documents'
    foreach ($name in 'a-plan.dwg', 'b-odd-date.pdf', 'c-model.ipt') { [void](Set-TestFile (Join-Path $root "Project B\$name") $name) }
    [void](Set-TestFile (Join-Path $root 'Project B\Sub\d-detail.dwg') 'd')
    [OdsmAudit2FileTime]::SetWrite((Join-Path $root 'Project B\b-odd-date.pdf'), 3000000000000000000)   # about year 11107
    $r = Get-LibraryLocalChangedPaths -Target ([pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }) -Files ([hashtable]::new([StringComparer]::OrdinalIgnoreCase)) -Scan (New-LibraryScanState -SourceRoot $root) -MaxEntries 100000 -MaxSeconds 30 -KnownBudget -1 -BaselineBudget 100000
    Assert (@($r.Paths).Count -eq 4 -and @($r.Paths) -contains 'Project B\b-odd-date.pdf' -and @($r.Paths) -contains 'Project B\Sub\d-detail.dwg') "Scan found $(@($r.Paths).Count) of 4 files: $(@($r.Paths) -join ', ')"
    Assert ($r.TreeComplete) 'A readable tree was not complete.'
}

# FS-2 (b). An unreadable folder is counted, named and logged, and the tree is not complete. The
#     pass itself still ends (PassDone), and the next pass keeps the last pass's count.
Invoke-Case 'FS-2 unreadable folder' {
    $root = New-Fixture 'fs2-acl\Design - Documents'
    [void](Set-TestFile (Join-Path $root 'Project A\open.dwg') 'open')
    [void](Set-TestFile (Join-Path $root 'Project A\Locked\tracked.dwg') 'tracked')
    [void](Set-TestFile (Join-Path $root 'Project A\Locked\Sub\new.dwg') 'new')
    $DataRoot = New-Fixture 'fs2-acl-data'
    Set-DenyList (Join-Path $root 'Project A\Locked')
    try {
        $target = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
        $files = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
        $r = Get-LibraryLocalChangedPaths -Target $target -Files $files -Scan (New-LibraryScanState -SourceRoot $root) -MaxEntries 100000 -MaxSeconds 30 -KnownBudget -1 -BaselineBudget 100000
        Assert (@($r.Paths) -contains 'Project A\open.dwg') "The readable file was not found: $(@($r.Paths) -join ', ')"
        Assert (-not $r.TreeComplete) 'The sweep said the tree is complete with a folder it could not read.'
        Assert ($r.PassDone -and $r.UnreadableFolders -eq 1 -and @($r.UnreadablePaths) -contains 'Project A\Locked') "Unreadable folders: $($r.UnreadableFolders) [$(@($r.UnreadablePaths) -join ', ')]"
        $log = [IO.File]::ReadAllText((Join-Path $DataRoot 'supervisor-error.log'))
        Assert ($log.Contains('Project A\Locked')) 'The unreadable folder was not logged.'
        $again = Get-LibraryLocalChangedPaths -Target $target -Files $files -Scan $r.Scan -MaxEntries 100000 -MaxSeconds 30 -KnownBudget 0 -BaselineBudget 100000
        Assert (-not $again.TreeComplete -and [int]$again.Scan.LastPassUnreadableFolders -eq 1 -and $again.UnreadableFolders -eq 1) 'The next pass lost the unreadable count.'
        Assert (@([IO.File]::ReadAllLines((Join-Path $DataRoot 'supervisor-error.log')) | Where-Object { $_ -like '*Project A\Locked*' }).Count -eq 2) 'Each pass should log its unreadable folders once.'
        # The background scan (its own runspace, as in a normal cycle) counts and logs the same
        # way, appending to the log: the earlier entries stay, the log is not rotated.
        $folder = New-Fixture 'fs2-acl-lib'
        Start-LibraryBackgroundScan -Target $target -Folder $folder -Files $files -Seconds 30
        while (-not $script:LibraryScanJobs[$folder].Handle.IsCompleted) { Start-Sleep -Milliseconds 100 }
        $background = Receive-LibraryBackgroundScan -Folder $folder
        Assert ($null -ne $background -and -not $background.TreeComplete -and $background.UnreadableFolders -eq 1) "Background scan: $(if ($background) { "unreadable $($background.UnreadableFolders)" } else { 'no result' })"
        $lines = @([IO.File]::ReadAllLines((Join-Path $DataRoot 'supervisor-error.log')) | Where-Object { $_ -like '*Project A\Locked*' })
        Assert ($lines.Count -eq 3 -and -not [IO.File]::Exists((Join-Path $DataRoot 'supervisor-error.log.1'))) "The background scan's entry replaced the log ($($lines.Count) entries kept)."
    } finally { Clear-DenyList (Join-Path $root 'Project A\Locked') }
    $clean = Get-LibraryLocalChangedPaths -Target $target -Files $files -Scan $again.Scan -MaxEntries 100000 -MaxSeconds 30 -KnownBudget 0 -BaselineBudget 100000
    Assert ($clean.TreeComplete -and $clean.UnreadableFolders -eq 0 -and @($clean.Paths) -contains 'Project A\Locked\Sub\new.dwg') 'A folder readable again did not complete the tree.'
}

# FS-2 (c). The library status exposes the count (and ST-6: the cycle deletes week-old scan
#     recovery files, keeps newer ones).
Invoke-Case 'FS-2 library status' {
    $base = New-Fixture 'fs2-status'
    $source = New-Fixture 'fs2-status\source'
    [void](Set-TestFile (Join-Path $source 'Locked\inside.dwg') 'x')
    $DataRoot = New-Fixture 'fs2-status\libraries'
    $folder = New-Fixture 'fs2-status\libraries\lib1'
    Save-LibraryJson ([pscustomobject]@{ DriveId = 'drive-1'; Account = 'user@contoso.invalid'; TenantId = 'tenant' }) (Join-Path $folder 'permission.json')
    $old = Join-Path $folder ('scan.json.recovery-' + [DateTime]::UtcNow.AddDays(-8).ToString('yyyyMMdd-HHmmssfff') + '-0badc0de.json')
    $recent = Join-Path $folder ('scan.json.recovery-' + [DateTime]::UtcNow.AddDays(-1).ToString('yyyyMMdd-HHmmssfff') + '-600dc0de.json')
    foreach ($path in $old, $recent) { [IO.File]::WriteAllText($path, '{}') }
    function Resolve-SyncLibrary { param($Mapping) [pscustomobject]@{ TargetType = 'SharePoint'; AuthMode = 'Delegated'; Account = 'user@contoso.invalid'; TenantId = 'tenant'; SourceRoot = $Mapping.SourceRoot; LibraryWebUrl = $Mapping.LibraryWebUrl; SyncMode = 'BidirectionalRepair'; DriveId = 'drive-1'; SiteId = 'site' } }
    function Clear-LibraryPermissionProbeArtifacts { 0 }
    function Get-CloudRemoteChangedPaths { param($Config, [int]$MaxPages = 10, $State = $null, [switch]$Drain, [scriptblock]$ShouldStop, [int]$CheckpointSeconds = 60, $UntrackedSink, $Result, [scriptblock]$BeforeCursorSave) @() }
    $mapping = [pscustomobject]@{ Id = 'lib1'; Name = 'Design'; SourceRoot = $source; LibraryWebUrl = 'https://contoso.invalid/sites/design'; TenantId = 'tenant'; Account = 'user@contoso.invalid'; Kind = 'SharePoint'; Status = 'Discovered' }
    Set-DenyList (Join-Path $source 'Locked')
    try { $report = Invoke-LibraryCycle -Mapping $mapping -Root $DataRoot }
    finally { Clear-DenyList (Join-Path $source 'Locked') }
    Assert ($report.Status -ne 'Blocked') "The cycle was blocked: $($report.Error)"
    Assert ([int]$report.ScanUnreadableFolders -eq 1) "Status ScanUnreadableFolders = $($report.ScanUnreadableFolders)"
    $published = Read-LibraryJson (Join-Path $folder 'status.json')
    Assert ([int]$published.ScanUnreadableFolders -eq 1) 'status.json does not carry the unreadable count.'
    Assert (-not [IO.File]::Exists($old) -and [IO.File]::Exists($recent)) 'Scan recovery files: the week-old one must go, the recent one stay.'
}

# FS-2 (d). The forced sweep passes the tree once (no retry loop until the deadline), its library
#     ends Incomplete with the folder named; the same tree readable again completes.
Invoke-Case 'FS-2 forced run' {
    $root = New-Fixture 'fs2-forced\Design - Documents'
    [void](Set-TestFile (Join-Path $root 'Project A\open.dwg') 'open')
    [void](Set-TestFile (Join-Path $root 'Project A\Locked\tracked.dwg') 'tracked')
    $folder = New-Fixture 'fs2-forced\lib1'
    $DataRoot = New-Fixture 'fs2-forced\data'
    $StatePath = Join-Path $folder 'state.json'
    $target = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
    $sweepRun = {
        param([string]$RunId)
        $record = New-LibraryForcedRecord -RunId $RunId -Trigger 'Manual' -DueLocal '' -NowUtc ([DateTime]::UtcNow) -MaxMinutes 10
        $entry = New-LibraryForcedEntry -Id 'lib1' -Name 'Design'
        $record.Libraries = @($entry)
        $run = New-LibraryForcedRun $record
        $state = Read-CloudState -Path $StatePath
        $timer = [Diagnostics.Stopwatch]::StartNew()
        Invoke-LibraryForcedSweep -Target $target -State $state -Folder $folder -ReviewSet (New-LibraryPathSet) -Run $run -Entry $entry
        Assert ($timer.Elapsed.TotalSeconds -lt 30) "The sweep ran $([int]$timer.Elapsed.TotalSeconds) s (retrying the unreadable folder?)."
        Assert (@($state.PendingPaths) -contains 'Project A\open.dwg') 'The readable file was not queued.'
        $state.PendingPaths = @()
        $entry.DeltaComplete = $true
        Update-LibraryForcedEntry -Run $run -Entry $entry -State $state -Awaiting ([hashtable]::new()) -Selection $null
        Complete-LibraryForcedRun -Run $run
        return [pscustomobject]@{ Record = $record; Entry = $entry }
    }
    $script:ForcedSyncDeadlineUtc = [DateTime]::UtcNow.AddSeconds(60)
    try {
        Set-DenyList (Join-Path $root 'Project A\Locked')
        try { $denied = & $sweepRun 'r1' } finally { Clear-DenyList (Join-Path $root 'Project A\Locked') }
        Assert (-not $denied.Entry.SweepComplete -and [int]$denied.Entry.UnreadableFolders -eq 1) "SweepComplete $($denied.Entry.SweepComplete), unreadable $($denied.Entry.UnreadableFolders)"
        Assert ($denied.Record.Status -eq 'Incomplete' -and $denied.Record.Summary.Contains('Project A\Locked')) "Run: $($denied.Record.Status): $($denied.Record.Summary)"
        Assert ([string]$denied.Entry.Error -like '*Project A\Locked*') "Library error: $($denied.Entry.Error)"
        $readable = & $sweepRun 'r2'
        Assert ($readable.Entry.SweepComplete -and $readable.Record.Status -eq 'Completed') "Readable tree: $($readable.Record.Status): $($readable.Record.Summary)"
    } finally { $script:ForcedSyncDeadlineUtc = $null }
}

# FS-3. A cloud change is applied only when the local file has the cloud size and a modified time
#     within 2 seconds; a newer local file is not it. An online-only placeholder (reports the cloud
#     size and time) counts as applied without being opened.
Invoke-Case 'FS-3 awaiting applied' {
    $root = New-Fixture 'fs3\Design - Documents'
    $local = Set-TestFile (Join-Path $root 'Project C\Layout.dwg') 'current revision, 2026 -- longer content'
    $localTime = [DateTime]::new(2026, 12, 9, 8, 0, 0, [DateTimeKind]::Utc)
    [IO.File]::SetLastWriteTimeUtc($local, $localTime)
    $size = (New-Object IO.FileInfo $local).Length
    $target = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
    $change = { param($Size, $Modified) [pscustomobject]@{ Path = 'Project C\Layout.dwg'; RemoteId = 'item-1'; Size = $Size; LastModifiedUtc = $Modified; Deleted = $false } }
    Assert (-not (Test-LibraryAwaitingCurrent -Target $target -Entry (& $change 12 ([DateTime]::new(2025, 3, 1, 2, 0, 0, [DateTimeKind]::Utc))))) 'An older, different cloud version counted as applied.'
    Assert (-not (Test-LibraryAwaitingCurrent -Target $target -Entry (& $change $size $localTime.AddHours(-1)))) 'A local file an hour newer than the cloud change counted as applied.'
    Assert (Test-LibraryAwaitingCurrent -Target $target -Entry (& $change $size $localTime.AddSeconds(1))) 'The applied change (same size, 1 s apart) was not recognised.'
    Assert (-not (Test-LibraryAwaitingCurrent -Target $target -Entry (& $change ($size + 1) $localTime))) 'A different size counted as applied.'
    Assert (Test-LibraryAwaitingCurrent -Target $target -Entry (& $change $size '')) 'Unknown cloud time with the same size was not applied.'
    $awaiting = [hashtable]::new([StringComparer]::Ordinal)
    [void](Add-LibraryAwaitingItems -Target $target -Awaiting $awaiting -Items @(& $change 12 ([DateTime]::new(2025, 3, 1, 2, 0, 0, [DateTimeKind]::Utc))) -NowUtc ([DateTime]::UtcNow))
    Assert ($awaiting.Count -eq 1) 'The older cloud change was not kept as awaiting.'
    # Placeholder: Offline attribute, held open with no sharing, so any content read would fail.
    $placeholder = Set-TestFile (Join-Path $root 'P1\B.pdf') 'content of P1\B.pdf'
    $cloudTime = [DateTime]::new(2026, 11, 2, 3, 4, 5, [DateTimeKind]::Utc)
    [IO.File]::SetLastWriteTimeUtc($placeholder, $cloudTime)
    (Get-Item -LiteralPath $placeholder).Attributes = 'Offline, Archive'
    $hold = [IO.File]::Open($placeholder, 'Open', 'Read', 'None')
    try {
        $entry = [pscustomobject]@{ Path = 'P1\B.pdf'; RemoteId = 'b'; Size = [long]19; LastModifiedUtc = $cloudTime.ToString('o'); Deleted = $false }
        Assert (Test-LibraryAwaitingCurrent -Target $target -Entry $entry) 'An online-only placeholder showing the cloud size and time was not applied.'
    } finally { $hold.Dispose(); (Get-Item -LiteralPath $placeholder).Attributes = 'Normal' }
}

# FS-7. A review item whose file is back as an online-only placeholder leaves review once its cloud
#     eTag equals the verified baseline; a changed cloud copy keeps it in review.
Invoke-Case 'FS-7 review placeholder' {
    $root = New-Fixture 'fs7\Design - Documents'
    $rel = 'Archive 2024\Bridge.dwg'
    $local = Set-TestFile (Join-Path $root $rel) 'bridge'
    $target = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
    $state = @{ Files = [hashtable]::new([StringComparer]::OrdinalIgnoreCase); PendingPaths = @($rel); ReviewPaths = @($rel)
        ReviewReasons = [hashtable]::new([StringComparer]::OrdinalIgnoreCase); HandoffSince = @{}; UnsyncedSince = @{} }
    $state.Files[$rel] = New-CloudFileStateEntry -Signature '6|1' -RemoteItem ([pscustomobject]@{ id = 'r1'; eTag = 'e1' }) -ContentHash 'H'
    $state.ReviewReasons[$rel] = "${rel}: Local file was deleted independently; it will not be recreated automatically."
    $cloudETag = 'e2'
    function Get-RemoteItem { param($DriveId, $RelativePath) [pscustomobject]@{ id = 'r1'; eTag = $cloudETag; size = 6; file = [pscustomobject]@{} } }
    (Get-Item -LiteralPath $local).Attributes = 'Offline, Archive'
    $hold = [IO.File]::Open($local, 'Open', 'Read', 'None')
    try {
        [void](Update-LibraryReviewPaths -Target $target -State $state -Folder 'fs7')
        Assert (@($state.ReviewPaths) -contains $rel) 'A placeholder whose cloud copy changed left review.'
        $cloudETag = 'e1'
        $cleared = Update-LibraryReviewPaths -Target $target -State $state -Folder 'fs7'
        Assert ($cleared -eq 1 -and @($state.ReviewPaths).Count -eq 0 -and -not $state.ReviewReasons.ContainsKey($rel)) "The placeholder with the baseline cloud copy stayed in review ($(@($state.ReviewPaths).Count))."
        Assert (@($state.PendingPaths).Count -eq 0 -and $state.Files.ContainsKey($rel)) 'Leaving review must also leave the queue and keep the baseline.'
    } finally { $hold.Dispose(); (Get-Item -LiteralPath $local).Attributes = 'Normal' }
}

# FS-8. An online-only .dwl lock file (from another PC) is never opened and means "not busy"; a
#     local lock file that is held still means busy.
Invoke-Case 'FS-8 busy check' {
    $root = New-Fixture 'fs8'
    $drawing = Set-TestFile (Join-Path $root 'E.dwg') 'local drawing'
    $lock = Set-TestFile (Join-Path $root 'E.dwl') 'lock from another PC'
    (Get-Item -LiteralPath $lock).Attributes = 'Offline, Archive'
    $hold = [IO.File]::Open($lock, 'Open', 'Read', 'None')
    try { Assert (-not (Test-LibraryFileBusy -FullPath $drawing -Item (Get-Item -LiteralPath $drawing))) 'An online-only lock file made the drawing busy (it was opened).' }
    finally { $hold.Dispose(); (Get-Item -LiteralPath $lock).Attributes = 'Normal' }
    $drawing2 = Set-TestFile (Join-Path $root 'F.dwg') 'open drawing'
    $held = [IO.File]::Open((Join-Path $root 'F.dwl'), 'Create', 'ReadWrite', 'None')
    try { Assert (Test-LibraryFileBusy -FullPath $drawing2 -Item (Get-Item -LiteralPath $drawing2)) 'A held local lock file was missed.' }
    finally { $held.Dispose() }
}

# FS-9 and contract 1. The engine's pull work files (prefix .onedrive-sync-monitor-, any case, any
#     suffix) are ignored by the ignore check, the folder scan and the watcher.
Invoke-Case 'FS-9 work files' {
    $guid = [guid]::NewGuid().ToString('N')
    $work = @(".onedrive-sync-monitor-$guid.partial", ".OneDrive-Sync-Monitor-$guid.prepull-backup", ".onedrive-sync-monitor-$guid.partial.tmp")
    foreach ($name in $work) { Assert (Test-LibraryIgnoredPath ('Project D\' + $name)) "Not ignored: $name" }
    Assert (-not (Test-LibraryIgnoredPath 'Project D\Section.dwg')) 'A drawing was ignored.'
    Assert (-not (Test-LibraryIgnoredPath 'Project D\.onedrive-sync-monitor.txt')) 'A name without the work-file prefix was ignored.'
    $source = New-Fixture 'fs9\source'
    [void](Set-TestFile (Join-Path $source 'Project D\Section.dwg') 'drawing')
    foreach ($name in $work) { [void](Set-TestFile (Join-Path $source ('Project D\' + $name)) 'work') }
    $scan = Get-LibraryLocalChangedPaths -Target ([pscustomobject]@{ SourceRoot = $source; DriveId = 'd' }) -Files @{} -Scan (New-LibraryScanState -SourceRoot $source) -MaxEntries 1000 -MaxSeconds 10 -KnownBudget 0
    Assert ((@($scan.Paths) -join '|') -eq 'Project D\Section.dwg') "Scan found: $(@($scan.Paths) -join ', ')"
    # The watcher: the work files of one pull appear next to the drawing.
    $watched = New-Fixture 'fs9\watched'
    $Root = New-Fixture 'fs9\libraries'
    $watchers = @{}
    Register-LibraryWatchers -Mappings @([pscustomobject]@{ Id = 'libw'; SourceRoot = $watched; Status = 'Discovered' }) -Watchers $watchers
    try {
        [void](Set-TestFile (Join-Path $watched 'Project D\Section.dwg') 'drawing')
        foreach ($name in $work) { [void](Set-TestFile (Join-Path $watched ('Project D\' + $name)) 'work') }
        Start-Sleep -Milliseconds 1500
        Add-LibraryFileEvents -Root $Root -Watchers $watchers
        $queued = @((Read-CloudState -Path (Join-Path $Root 'libw\state.json')).PendingPaths)
        Assert ((($queued | Sort-Object) -join '|') -eq 'Project D\Section.dwg') "Watcher queued: $($queued -join ', ')"
    } finally {
        foreach ($kind in 'Changed', 'Created', 'Deleted', 'Renamed', 'Error') { Unregister-Event -SourceIdentifier ('OneDriveMultiLibrarySync.libw.' + $kind) -ErrorAction SilentlyContinue }
        $watchers['libw'].Watcher.Dispose()
        Get-Event -ErrorAction SilentlyContinue | Remove-Event -ErrorAction SilentlyContinue
        $script:LibrarySyncOptions = $null
    }
}

# P3. A name GetExtension rejects (control character, " < > |; reachable over SMB or on older
#     volumes, refused by NTFS on this build, so tested on the name) is classified by its last
#     dot, and the ignore check (called for every scanned entry) goes on; ordinary names keep
#     their class.
Invoke-Case 'P3 file class' {
    foreach ($c in [char]7, [char]9, '"', '<', '>', '|') {
        $path = 'sub\drawing' + $c + 'x.dwg'
        Assert ((Get-LibraryFileClass -Path $path) -eq 'Priority') "A name with U+$('{0:X4}' -f [int][char]$c) was not classified."
    }
    $expected = [ordered]@{ 'a\Plan.DWG' = 'Priority'; 'a\noext' = 'Normal'; 'a\trail.' = 'Normal'; 'a\.bak' = 'EndOfDay'; 'a\x.y.bak' = 'EndOfDay'; 'a\lock.dwl' = 'Excluded'; 'a\notes.txt' = 'Normal' }
    foreach ($path in $expected.Keys) { Assert ((Get-LibraryFileClass -Path $path) -eq $expected[$path]) "Class of $path is $(Get-LibraryFileClass -Path $path), expected $($expected[$path])." }
    $script:LibrarySyncOptions = Get-LibrarySyncOptions
    try { Assert (-not (Test-LibraryIgnoredPath ('sub\m' + [char]7 + 'iddle.dwg'))) 'The ignore check failed on a control character.' }
    finally { $script:LibrarySyncOptions = $null }
}

# Contract 4. The engine's broken-character refusal is a review reason.
Invoke-Case 'Contract 4 review reason' {
    Assert (Test-LibraryReviewRequired 'Docs\x.dwg: Local name has a character OneDrive cannot store (an unpaired surrogate); rename it.') 'The broken-character message is not a review reason.'
    Assert (-not (Test-LibraryReviewRequired 'Docs\x.dwg: The operation has timed out.')) 'A timeout became a review reason.'
}

# Contract 5. The connection limit is raised once, at supervisor start (after the functions-only
#     return, before the supervisor runs).
Invoke-Case 'Contract 5 connection limit' {
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $script:RepoRoot 'MultiLibrarySync.ps1'), [ref]$null, [ref]$null)
    $top = @($ast.EndBlock.Statements)
    $loadOnly = -1; $limit = -1; $supervisor = -1
    for ($i = 0; $i -lt $top.Count; $i++) {
        $text = $top[$i].Extent.Text
        if ($loadOnly -lt 0 -and $top[$i] -is [Management.Automation.Language.IfStatementAst] -and $text -match '^if\s*\(\s*\$LoadFunctionsOnly\s*\)') { $loadOnly = $i }
        if ($top[$i] -is [Management.Automation.Language.AssignmentStatementAst] -and $top[$i].Left.Extent.Text -match '^\[(System\.)?Net\.ServicePointManager\]::DefaultConnectionLimit$' -and $top[$i].Right.Extent.Text.Trim() -eq '16') { $limit = $i }
        if ($text -match 'Invoke-LibrarySupervisor\s+-Root') { $supervisor = $i }
    }
    Assert ($loadOnly -ge 0 -and $supervisor -gt 0) 'The script layout was not recognised.'
    Assert ($limit -gt $loadOnly -and $limit -lt $supervisor) "DefaultConnectionLimit = 16 is not set at supervisor start (statement $limit, functions-only return $loadOnly, supervisor $supervisor)."
}

# P2 and contract 2. Every runspace and job script block starts with $ErrorActionPreference =
#     'Stop'; a transfer worker in the pool really runs with Stop.
Invoke-Case 'P2 worker error preference' {
    $file = Join-Path $script:RepoRoot 'MultiLibrarySync.ps1'
    $ast = [Management.Automation.Language.Parser]::ParseFile($file, [ref]$null, [ref]$null)
    $blocks = New-Object 'System.Collections.Generic.List[object]'
    foreach ($call in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Extent.Text -eq 'AddScript' }, $true)) {
        $argument = $call.Arguments[0]
        if ($argument -is [Management.Automation.Language.ScriptBlockExpressionAst]) { $blocks.Add($argument.ScriptBlock); continue }
        $name = $argument.VariablePath.UserPath
        $scope = $call.Parent; while ($scope -and $scope -isnot [Management.Automation.Language.FunctionDefinitionAst]) { $scope = $scope.Parent }
        $assigned = @($scope.FindAll({ param($n) $n -is [Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq ('$' + $name) -and $n.Right -is [Management.Automation.Language.CommandExpressionAst] -and $n.Right.Expression -is [Management.Automation.Language.ScriptBlockExpressionAst] }, $true))
        Assert ($assigned.Count -eq 1) "The script block passed as `$$name was not found."
        $blocks.Add($assigned[0].Right.Expression.ScriptBlock)
    }
    foreach ($job in $ast.FindAll({ param($n) $n -is [Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Start-Job' }, $true)) {
        $blocks.Add(@($job.CommandElements | Where-Object { $_ -is [Management.Automation.Language.ScriptBlockExpressionAst] })[0].ScriptBlock)
    }
    Assert ($blocks.Count -ge 4) "Expected the scan, transfer, heartbeat and sign-in job blocks; found $($blocks.Count)."
    foreach ($block in $blocks) {
        $first = @($block.EndBlock.Statements)[0].Extent.Text
        Assert ($first -match "^\`$ErrorActionPreference\s*=\s*'Stop'$") "A runspace block at line $($block.Extent.StartLineNumber) starts with: $first"
    }
    . $script:StubFile
    Reset-TransferPool
    $env:ODSM_AUDIT2_TRANSFER_SECONDS = '0'
    try {
        $work = @(foreach ($n in 1..2) { [pscustomobject]@{ Path = "w$n.dwg"; KnownEntry = $null; DeferDownload = $false; AllowCreate = $false; DeferMissing = $true } })
        $results = @(Invoke-LibraryTransfers -Target ([pscustomobject]@{ SourceRoot = 'C:\odsm-none'; DriveId = 'd' }) -Work $work -Threads 2)
        Assert ($results.Count -eq 2 -and @($results | Where-Object { $_.Eap -eq 'Stop' }).Count -eq 2) "Pool workers ran with: $(@($results.Eap) -join ', ') $(@($results.Errors) -join '; ')"
    } finally { Reset-TransferPool; $env:ODSM_AUDIT2_TRANSFER_SECONDS = $null }
}

# ST-1. While a transfer runs, the library status (and the summary CheckedUtc) is refreshed; a
#     one-item batch goes through the same pool loop (it ran inline and blocked before).
Invoke-Case 'ST-1 status during a long transfer' {
    . $script:StubFile
    Reset-TransferPool
    $calls = New-Object 'System.Collections.Generic.List[DateTime]'
    function Publish-LibraryReport { param($Report, [string]$Root) $calls.Add([DateTime]::UtcNow) }
    $script:LibraryTransferStatusSeconds = 1
    $env:ODSM_AUDIT2_TRANSFER_SECONDS = '4'
    try {
        $state = @{ Files = [hashtable]::new([StringComparer]::OrdinalIgnoreCase); PendingPaths = @('big\model.nwd'); ReviewPaths = @(); ReviewReasons = @{}; HandoffSince = @{} }
        $report = [ordered]@{ Id = 'lib1'; Pushed = 0; Pulled = 0; CheckedUtc = '2000-01-01T00:00:00.0000000Z' }
        $work = @([pscustomobject]@{ Path = 'big\model.nwd'; KnownEntry = $null; DeferDownload = $false; AllowCreate = $true; DeferMissing = $false })
        $errors = New-Object 'System.Collections.Generic.List[string]'
        Invoke-LibraryWork -Target ([pscustomobject]@{ SourceRoot = 'C:\odsm-none'; DriveId = 'd' }) -State $state -Work $work -Report $report -Options ([pscustomobject]@{ TransferThreads = 3 }) -CloudMissing ([pscustomobject]@{ Since = @{}; Changed = $false }) -Errors $errors -Root (New-Fixture 'st1')
        Assert ($calls.Count -ge 2) "The status was refreshed $($calls.Count) times during a 4-second transfer (every second expected)."
        Assert ([string]$report.CheckedUtc -gt '2000-01-02') 'The report CheckedUtc was not refreshed.'
        Assert (@($state.PendingPaths).Count -eq 0 -and $errors.Count -eq 0) "The transfer result was not applied: $($errors -join '; ')"
    } finally { $script:LibraryTransferStatusSeconds = 30; $env:ODSM_AUDIT2_TRANSFER_SECONDS = $null; Reset-TransferPool }
}

# ST-2. A stored first-seen/since time ahead of the clock (written while it ran fast) is treated as
#     now and written back: hand-off, unsynced, cloud-missing, awaiting FirstSeenUtc, evening sweep.
Invoke-Case 'ST-2 clock stepped back' {
    $t0 = [DateTime]::SpecifyKind([DateTime]'2026-06-01T03:00:00', 'Utc')
    $now = $t0
    function Get-LibraryUtcNow { return $now }
    function Test-LibraryOneDriveStall { param($NowUtc) return $false }
    $cloudState = 0
    function Get-LibraryCloudFilesState { param($Path) return $cloudState }
    $root = New-Fixture 'st2\Design - Documents'
    $target = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
    $file = Set-TestFile (Join-Path $root 'drawing.dwg') 'edited yesterday, OneDrive never uploaded it'
    [IO.File]::SetLastWriteTimeUtc($file, $t0.AddDays(-1)); [IO.File]::SetCreationTimeUtc($file, $t0.AddDays(-1))
    $ahead = $t0.AddHours(6).ToString('o')
    # Unsynced since: the file is rescued or reported as stuck 10 minutes from now, not in 6 hours.
    $state = Read-CloudState -Path (Join-Path $root 'none.json')
    $state.UnsyncedSince['drawing.dwg'] = $ahead
    $first = Get-LibraryHandoffDecision -Target $target -State $state -Path 'drawing.dwg' -Minutes 10 -NowUtc $t0
    Assert ($first.Action -eq 'Wait' -and (ConvertTo-LibraryUtc $state.UnsyncedSince['drawing.dwg']) -eq $t0) "UnsyncedSince was not set to now: $($state.UnsyncedSince['drawing.dwg'])"
    $later = Get-LibraryHandoffDecision -Target $target -State $state -Path 'drawing.dwg' -Minutes 10 -NowUtc $t0.AddMinutes(11)
    Assert ($later.UnsyncedMinutes -ge 10 -and $later.Reason -eq 'waiting for OneDrive (not stalled)') "11 minutes later: $($later.UnsyncedMinutes) min, $($later.Reason)"
    # Hand-off since (no local file): OneDrive gets its 10 minutes from now.
    $state.HandoffSince['gone.dwg'] = $ahead
    [void](Get-LibraryHandoffDecision -Target $target -State $state -Path 'gone.dwg' -Minutes 10 -NowUtc $t0)
    Assert ((ConvertTo-LibraryUtc $state.HandoffSince['gone.dwg']) -eq $t0) "HandoffSince was not set to now: $($state.HandoffSince['gone.dwg'])"
    $gone = Get-LibraryHandoffDecision -Target $target -State $state -Path 'gone.dwg' -Minutes 10 -NowUtc $t0.AddMinutes(11)
    Assert ($gone.Action -eq 'Proceed') "A missing local file waited past its hand-off time: $($gone.Reason)"
    # Cloud missing: the 24-hour wait runs from now.
    $cloudState = 8
    $missing = [hashtable]::new([StringComparer]::OrdinalIgnoreCase); $missing['drawing.dwg'] = $t0.AddHours(30).ToString('o')
    $wait = Get-LibraryHandoffDecision -Target $target -State $state -Path 'drawing.dwg' -Minutes 10 -CloudMissing $missing -NowUtc $t0
    Assert ($wait.Action -eq 'Wait' -and (ConvertTo-LibraryUtc $missing['drawing.dwg']) -eq $t0) "Cloud-missing time was not set to now: $($missing['drawing.dwg'])"
    $review = Get-LibraryHandoffDecision -Target $target -State $state -Path 'drawing.dwg' -Minutes 10 -CloudMissing $missing -NowUtc $t0.AddHours(25)
    Assert ($review.Action -eq 'Proceed' -and -not $review.DeferMissing) "25 hours later: $($review.Action) $($review.Reason)"
    $folder = New-Fixture 'st2\lib'
    Save-LibraryCloudMissing -Folder $folder -CloudMissing ([pscustomobject]@{ Since = @{ 'a.dwg' = $t0.AddDays(2).ToString('o'); 'b.dwg' = $t0.AddHours(-1).ToString('o') }; Changed = $true })
    $read = Read-LibraryCloudMissing -Folder $folder
    Assert ($read.Changed -and (ConvertTo-LibraryUtc $read.Since['a.dwg']) -eq $t0 -and (ConvertTo-LibraryUtc $read.Since['b.dwg']) -eq $t0.AddHours(-1)) 'Reading cloud-missing.json did not set a future time to now.'
    # Awaiting FirstSeenUtc.
    $awaiting = [hashtable]::new([StringComparer]::Ordinal)
    $awaiting['id1'] = [pscustomobject]@{ Path = 'P1\new.dwg'; RemoteId = 'id1'; Size = 5; LastModifiedUtc = $t0.ToString('o'); FirstSeenUtc = $t0.AddDays(30).ToString('o'); Deleted = $false }
    Assert (Update-LibraryAwaiting -Target $target -Folder 'st2' -Awaiting $awaiting -MaxSeconds 0) 'Correcting FirstSeenUtc did not mark awaiting changed.'
    Assert ($awaiting.ContainsKey('id1') -and (ConvertTo-LibraryUtc $awaiting['id1'].FirstSeenUtc) -eq $t0) "FirstSeenUtc: $($awaiting['id1'].FirstSeenUtc)"
    $awaiting['id1'].FirstSeenUtc = $t0.AddDays(30).ToString('o')
    [void](Add-LibraryAwaitingItems -Target $target -Awaiting $awaiting -Items @([pscustomobject]@{ Path = 'P1\new.dwg'; RemoteId = 'id1'; Size = 6; LastModifiedUtc = $t0; Deleted = $false }) -NowUtc $t0)
    Assert ((ConvertTo-LibraryUtc $awaiting['id1'].FirstSeenUtc) -eq $t0) "A repeated change kept a future FirstSeenUtc: $($awaiting['id1'].FirstSeenUtc)"
    $awaiting['id1'].FirstSeenUtc = $t0.AddDays(30).ToString('o')
    $entry = New-LibraryForcedEntry -Id 'lib' -Name 'Design'
    Set-LibraryForcedAwaiting -Entry $entry -Awaiting $awaiting
    Assert ($entry.CloudNotApplied -eq 1 -and (ConvertTo-LibraryUtc $awaiting['id1'].FirstSeenUtc) -eq $t0) 'The forced-sync report kept a future FirstSeenUtc.'
    # Evening sweep: a sweep recorded two days ahead counts as done now; the next evening is due.
    $evening = Get-Date -Year 2026 -Month 6 -Day 1 -Hour 19 -Minute 0 -Second 0 -Millisecond 0
    $sweepState = @{ LastEveningSweepUtc = $evening.AddDays(2).ToUniversalTime().ToString('o') }
    Assert (-not (Test-LibraryEndOfDaySweepDue -State $sweepState -Hour 18 -Now $evening)) 'A sweep recorded ahead of the clock made the sweep due at once.'
    Assert ((ConvertTo-LibraryUtc $sweepState.LastEveningSweepUtc) -eq $evening.ToUniversalTime()) "LastEveningSweepUtc was not set to now: $($sweepState.LastEveningSweepUtc)"
    Assert (Test-LibraryEndOfDaySweepDue -State $sweepState -Hour 18 -Now $evening.AddDays(1)) 'The next evening sweep was not due.'
}

# ST-3. forced-sync.json and cloud-missing.json fall back to <path>.last-good (kept by every save)
#     after a save cut off inside File.Replace, or a damaged live file.
Invoke-Case 'ST-3 last-good fallback' {
    $root = New-Fixture 'st3'
    $DataRoot = $root
    $interrupt = {
        param([string]$Path, [string]$NewText)
        # What File.Replace leaves when the process dies between its two renames.
        if ([IO.File]::Exists($Path + '.last-good')) { [IO.File]::Delete($Path + '.last-good') }
        [IO.File]::Move($Path, $Path + '.last-good')
        [IO.File]::WriteAllText((Join-Path (Split-Path -Parent $Path) ('.' + (Split-Path -Leaf $Path) + '.' + [guid]::NewGuid().ToString('N') + '.tmp')), $NewText)
    }
    $options = Get-LibrarySyncOptions
    $now = [DateTime]::UtcNow
    $slot = Get-LibraryForcedSlot -NowUtc $now -Time ([string]$options.ForcedSyncTime) -TimeZoneId ([string]$options.ForcedSyncTimeZone)
    $record = New-LibraryForcedRecord -RunId $slot.Id -Trigger 'Schedule' -DueLocal '' -NowUtc $slot.Utc -MaxMinutes 150
    $record.DeadlineUtc = $now.AddMinutes(90).ToString('o')
    Save-LibraryForcedRecord $record $root
    Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = $slot.Id }) (Join-Path $root 'forced-sync-schedule.json')
    $record.HeartbeatUtc = $now.ToString('o'); Save-LibraryForcedRecord $record $root
    $recordPath = Join-Path $root 'forced-sync.json'
    Assert ([IO.File]::Exists($recordPath + '.last-good')) 'Saving the run record kept no .last-good copy.'
    & $interrupt $recordPath '{"RunId":"x","Status":"Running"}'
    $action = Get-LibraryForcedSyncAction -NowUtc $now -Options $options -Root $root
    Assert ($null -ne $action -and $action.Action -eq 'Resume') "After a cut-off save the run was not resumed: $(if ($action) { $action.Action } else { 'no action' })"
    [IO.File]::WriteAllBytes($recordPath, (New-Object byte[] 64))
    Assert ((Read-LibraryForcedFile $root 'forced-sync.json').Status -eq 'Running') 'A zero-filled run record did not fall back to .last-good.'
    [IO.File]::WriteAllText($recordPath, 'null')
    Assert ((Read-LibraryForcedFile $root 'forced-sync.json').Status -eq 'Running') 'An empty (null) run record did not fall back to .last-good.'
    $folder = New-Fixture 'st3\lib'
    $missing = Read-LibraryCloudMissing $folder
    $missing.Since['P1\drawing.dwg'] = $now.AddHours(-23).ToString('o')
    Save-LibraryCloudMissing $folder $missing; Save-LibraryCloudMissing $folder $missing
    Assert ([IO.File]::Exists((Join-Path $folder 'cloud-missing.json.last-good'))) 'Saving cloud-missing.json kept no .last-good copy.'
    & $interrupt (Join-Path $folder 'cloud-missing.json') '{}'
    $back = Read-LibraryCloudMissing $folder
    Assert ($back.Since.Count -eq 1 -and $back.Since.ContainsKey('P1\drawing.dwg')) "cloud-missing after the cut-off save: $($back.Since.Count) timers (was 1)"
    [IO.File]::WriteAllBytes((Join-Path $folder 'cloud-missing.json'), (New-Object byte[] 64))
    Assert ((Read-LibraryCloudMissing $folder).Since.Count -eq 1) 'A zero-filled cloud-missing.json did not fall back to .last-good.'
}

# ST-4. Awaiting entries first seen over 7 days ago are dropped (logged with a count); the report
#     lists the entries still waited for before the stale ones.
Invoke-Case 'ST-4 awaiting order and age' {
    $t0 = [DateTime]::SpecifyKind([DateTime]'2026-06-10T03:00:00', 'Utc')
    $now = $t0
    function Get-LibraryUtcNow { return $now }
    $logs = New-Object 'System.Collections.Generic.List[string]'
    function Write-CloudLog { param([string]$Message) $logs.Add($Message) }
    $root = New-Fixture 'st4\Design - Documents'
    $target = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
    $awaiting = [hashtable]::new([StringComparer]::Ordinal)
    $add = { param($Id, $Path, $Seen) $awaiting[$Id] = [pscustomobject]@{ Path = $Path; RemoteId = $Id; Size = 10; LastModifiedUtc = $t0.ToString('o'); FirstSeenUtc = $Seen.ToString('o'); Deleted = $false } }
    foreach ($i in 1..3) { & $add "dead$i" "P100\Rev A\D0$i.dwg" $t0.AddDays(-8).AddMinutes($i) }
    & $add 'stale' 'P150\old.pdf' $t0.AddDays(-2)
    & $add 'fresh1' 'P200\today-1.pdf' $t0.AddHours(-1)
    & $add 'fresh2' 'P200\today-3.pdf' $t0.AddHours(-3)
    Assert (Update-LibraryAwaiting -Target $target -Folder 'st4' -Awaiting $awaiting -MaxSeconds 0) 'Dropping old entries did not mark awaiting changed.'
    Assert ($awaiting.Count -eq 3 -and -not $awaiting.ContainsKey('dead1')) "Awaiting has $($awaiting.Count) entries: $(@($awaiting.Keys) -join ', ')"
    Assert (@($logs | Where-Object { $_ -like 'AWAITING-DROPPED*3*' }).Count -eq 1) "The drop was not logged with its count: $($logs -join ' / ')"
    $paths = @(Get-LibraryAwaitingPaths -Awaiting $awaiting -NowUtc $t0)
    Assert (($paths -join '|') -eq 'P200\today-3.pdf|P200\today-1.pdf|P150\old.pdf') "Report order: $($paths -join ', ')"
    $entry = New-LibraryForcedEntry -Id 'lib' -Name 'Design'
    Set-LibraryForcedAwaiting -Entry $entry -Awaiting $awaiting
    Assert ($entry.CloudNotApplied -eq 2 -and $entry.StaleAwaiting -eq 1 -and @($entry.NotAppliedPaths)[0] -eq 'P200\today-3.pdf') "Report: not applied $($entry.CloudNotApplied), stale $($entry.StaleAwaiting), first $(@($entry.NotAppliedPaths)[0])"
}

# ST-6. Scan recovery files older than 7 days are deleted (stamp in the name, or the file time);
#     newer ones and other files stay.
Invoke-Case 'ST-6 scan recovery cleanup' {
    $folder = New-Fixture 'st6'
    $name = { param([DateTime]$When, [string]$Tag) Join-Path $folder ('scan.json.recovery-' + $When.ToString('yyyyMMdd-HHmmssfff') + '-' + $Tag + '.json') }
    $old = & $name ([DateTime]::UtcNow.AddDays(-8)) 'aaaa0001'
    $recent = & $name ([DateTime]::UtcNow.AddDays(-6)) 'aaaa0002'
    $unstamped = Join-Path $folder 'scan.json.recovery-manual.json'
    $others = @((Join-Path $folder 'scan.json'), (Join-Path $folder 'state.json'))
    foreach ($path in @($old, $recent, $unstamped) + $others) { [IO.File]::WriteAllText($path, '{}') }
    [IO.File]::SetLastWriteTimeUtc($unstamped, [DateTime]::UtcNow.AddDays(-10))
    [IO.File]::SetLastWriteTimeUtc($others[1], [DateTime]::UtcNow.AddDays(-30))
    $removed = Remove-LibraryOldScanRecovery -Folder $folder
    Assert ($removed -eq 2 -and -not [IO.File]::Exists($old) -and -not [IO.File]::Exists($unstamped)) "Removed $removed; old left: $([IO.File]::Exists($old)), unstamped left: $([IO.File]::Exists($unstamped))"
    Assert ([IO.File]::Exists($recent) -and [IO.File]::Exists($others[0]) -and [IO.File]::Exists($others[1])) 'A recent recovery file or another file was deleted.'
}
}
finally {
    Reset-TransferPool
    if ($script:LibraryScanPool) { try { $script:LibraryScanPool.Dispose() } catch { } }
    try { [IO.Directory]::Delete('\\?\' + $script:TestRoot, $true) } catch { }
}
if ($script:Failures.Count) { "FAIL: audit2 supervisor: $($script:Failures.Count) of $($script:Ran) cases failed: $($script:Failures -join ', ')"; exit 1 }
"PASS: audit2 supervisor ($($script:Ran) cases: unreadable folders and bad file times, awaiting applied check, review placeholders, online-only lock files, work files, file class, review reason, connection limit, worker error preference, status during transfers, clock stepped back, last-good fallback, awaiting order and age, scan recovery cleanup)."
exit 0
