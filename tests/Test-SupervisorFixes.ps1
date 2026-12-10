param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
$testSourceRoot = $SourceRoot
$testRoot = Join-Path $env:TEMP ('OdsmSupervisorTest-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot -Force | Out-Null
# Logs and data go to the temporary folder, never to the real OneDriveSyncMonitor folder.
$realMonitorFolder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OneDriveSyncMonitor'
$env:LOCALAPPDATA = Join-Path $testRoot 'localappdata'
. (Join-Path $SourceRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
if ((Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor') -ieq $realMonitorFolder -or $DataRoot.StartsWith($realMonitorFolder, [StringComparison]::OrdinalIgnoreCase)) { throw 'Refusing to run: the test points at the real OneDriveSyncMonitor folder.' }
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

try {
# 1. A file path of 248+ characters carries the \\?\ prefix; the busy check must not throw on it.
& {
    $long = '\\?\' + $testRoot
    foreach ($segment in 1..4) { $long += '\' + ('segment' + $segment + '-' + ('x' * 60)) }
    [void][IO.Directory]::CreateDirectory($long)
    $file = $long + '\drawing.dwg'
    [IO.File]::WriteAllText($file, 'content')
    Assert ($file.Length -ge 300) 'Test path is not long enough.'
    $item = [pscustomobject]@{ Name = 'drawing.dwg' }
    Assert (-not (Test-LibraryFileBusy -FullPath $file -Item $item)) 'Closed long-path file reported busy.'
    [IO.File]::WriteAllText($long + '\~$drawing.dwg', 'owner')
    Assert (Test-LibraryFileBusy -FullPath $file -Item $item) 'Owner file beside a long-path file was missed.'
    [IO.File]::Delete($long + '\~$drawing.dwg')
    $lock = [IO.File]::Open($long + '\drawing.dwl', [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try { Assert (Test-LibraryFileBusy -FullPath $file -Item $item) 'Held AutoCAD lock beside a long-path file was missed.' }
    finally { $lock.Dispose() }
    Assert (-not (Test-LibraryFileBusy -FullPath $file -Item $item)) 'Released AutoCAD lock still reported busy.'
}
# 2. Requeueing 2,000 path-limit reviews against 20,000 queued files is fast and keeps order.
& {
    function Write-CloudLog {}
    function Test-CloudServerPathSupported { return $true }
    function Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\nowhere\' + $RelativePath }
    function Get-CloudLocalFileItemIfPresent { return $null }
    $reason = "Cloud path is 404 characters and exceeds Microsoft's 400-character SharePoint/OneDrive URL-path limit; shorten or move the cloud path before retrying."
    $pending = @(1..20000 | ForEach-Object { "queue\file$_.pdf" })
    $reviews = New-Object 'System.Collections.Generic.List[string]'
    $reasons = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($i in 1..2000) { $path = "review\long$i.pdf"; $reviews.Add($path); $reasons[$path] = $reason }
    foreach ($i in 1..5) { $path = "review\other$i.dgn"; $reviews.Add($path); $reasons[$path] = 'Local and cloud versions have no verified common baseline' }
    # One requeued path is already queued (different case): it keeps its place, no duplicate.
    $pending += 'REVIEW\LONG7.pdf'
    $state = @{ Files = @{}; PendingPaths = $pending; ReviewPaths = $reviews.ToArray(); ReviewReasons = $reasons }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $changed = Update-LibraryReviewPaths -Target @{} -State $state -Folder 'perf' -MaxPaths 0
    $seconds = $timer.Elapsed.TotalSeconds
    Assert ($seconds -lt 5) ("Requeue took $seconds seconds.")
    Assert ($changed -eq 2000) "Requeued $changed reviews, expected 2000."
    $expectedPending = @($pending) + @(1..2000 | Where-Object { $_ -ne 7 } | ForEach-Object { "review\long$_.pdf" })
    Assert (@($state.PendingPaths).Count -eq $expectedPending.Count) 'Queue length differs from the old result.'
    Assert ((@($state.PendingPaths) -join '|') -ceq ($expectedPending -join '|')) 'Queue order differs from the old result.'
    Assert ((@($state.ReviewPaths) -join '|') -ceq ((1..5 | ForEach-Object { "review\other$_.dgn" }) -join '|')) 'Remaining review items differ.'
    Assert ($state.ReviewReasons.Count -eq 5) 'Requeued review reasons were kept.'
}
# 2b. The shared list helpers and the batched gone-path removal match the old list filters.
& {
    $set = New-LibraryPathSet @('B', 'd')
    Assert (((Remove-LibraryListPaths @('a', 'b', 'c', 'D', 'b') $set) -join ',') -ceq 'a,c') 'Remove helper result differs.'
    Assert (((Add-LibraryListPaths @('a', 'b', 'a') @('B', 'c', 'c')) -join ',') -ceq 'a,b,c') 'Add helper result differs.'
    Assert ((Remove-LibraryListPaths $null $set).Count -eq 0 -and (Add-LibraryListPaths $null @('x')).Count -eq 1) 'Helpers fail on an empty list.'
    function Get-RemoteItem { return $null }
    function Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\odsm-test-nowhere\' + $RelativePath }
    $state = @{ Files = @{ 'gone.dwg' = @{} }; PendingPaths = @('keep.dwg', 'gone.dwg'); ReviewPaths = @('gone.dwg', 'r.dwg'); ReviewReasons = @{ 'gone.dwg' = 'x' } }
    $leaving = New-LibraryPathSet
    Assert (Clear-LibraryGonePath -Target @{} -State $state -Path 'gone.dwg' -PendingRemovals $leaving) 'Gone path was not cleared.'
    Assert ($leaving.Contains('gone.dwg') -and @($state.PendingPaths).Count -eq 2) 'Batched removal changed the queue early.'
    Assert ((@($state.ReviewPaths) -join ',') -eq 'r.dwg' -and -not $state.Files.ContainsKey('gone.dwg') -and -not $state.ReviewReasons.ContainsKey('gone.dwg')) 'Gone path left review state behind.'
    [void](Clear-LibraryGonePath -Target @{} -State @{ Files = @{}; PendingPaths = @('a', 'b'); ReviewPaths = @(); ReviewReasons = @{} } -Path 'a')
}
# 5. A lingering registry entry for an old mount point does not block the live mapping of the same library.
& {
    function Test-CompanyBackupSafePath { param([string]$Path, [string[]]$AccountRoots) return $Path -notlike '*Old*' }
    $tenant = '11111111-2222-3333-4444-555555555555'
    $url = 'https://contoso.sharepoint.com/sites/Design/Shared Documents'
    $live = 'D:\Users\u\contoso\Design - Documents'
    $evidence = [pscustomobject]@{
        Accounts = @([pscustomobject]@{ UserFolder = 'D:\Users\u\OneDrive - contoso'; TenantId = $tenant; Account = 'a@contoso.com'; Scopes = @{ live = $live } })
        Providers = @(
            [pscustomobject]@{ UrlNamespace = $url; MountPoint = $live; ScopeId = 'live'; TenantIds = @($tenant) },
            [pscustomobject]@{ UrlNamespace = $url; MountPoint = 'D:\Users\u\Old\Design - Documents'; ScopeId = 'old'; TenantIds = @($tenant) },
            [pscustomobject]@{ UrlNamespace = $url; MountPoint = 'D:\Users\u\contoso\Design - Documents 1'; ScopeId = 'stale'; TenantIds = @($tenant) })
    }
    $rows = @(Get-SyncMappings -Evidence $evidence)
    $liveRow = @($rows | Where-Object { $_.SourceRoot -eq $live })
    Assert ($rows.Count -eq 3 -and $liveRow.Count -eq 1) 'Mappings were not all reported.'
    Assert ($liveRow[0].Status -eq 'Discovered') ('Live mapping is ' + $liveRow[0].Status + ' because of a stale entry.')
    # Two verified mappings of one library still block each other.
    $evidence.Accounts[0].Scopes['stale'] = 'D:\Users\u\contoso\Design - Documents 1'
    $rows = @(Get-SyncMappings -Evidence $evidence)
    Assert (@($rows | Where-Object { $_.SourceRoot -notlike '*Old*' -and $_.Status -eq 'MappingConflict' }).Count -eq 2) 'Two verified mappings of one library were not both blocked.'
}
# 6. Abandoned-review checks rotate through the whole review list.
& {
    $script:LibraryAbandonedCursor = @{}
    $script:seen = New-Object 'System.Collections.Generic.List[string]'
    function Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\odsm-test-nowhere\' + $RelativePath }
    function Clear-LibraryGonePath { return $false }
    $state = @{ ReviewPaths = @('a', 'b', 'c', 'd', 'e') }
    $progress = { param($path) $script:seen.Add($path) }
    foreach ($round in 1..3) { [void](Clear-LibraryAbandonedReviewPaths -Target @{} -State $state -Folder 'lib' -MaxPaths 2 -OnProgress $progress) }
    Assert (($script:seen -join ',') -eq 'a,b,c,d,e,a') ('Abandoned check order: ' + ($script:seen -join ','))
    [void](Clear-LibraryAbandonedReviewPaths -Target @{} -State $state -Folder 'other' -MaxPaths 1 -OnProgress $progress)
    Assert ($script:seen[$script:seen.Count - 1] -eq 'a') 'Libraries share one abandoned-review cursor.'
}
# 7. Past the 2,000-file budget the queue is examined from a rotating start; priority files stay first.
& {
    $script:LibraryQueueCursor = @{}
    $paths = New-Object 'System.Collections.Generic.List[string]'
    foreach ($i in 1..100) { $paths.Add("p$i.dwg") }
    foreach ($i in 1..4900) { $paths.Add("n$i.txt") }
    $examined = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($cycle in 1..3) {
        $order = Get-LibraryExamineOrder -Paths $paths -PriorityCount 100 -Budget 2000 -Folder 'lib'
        Assert ($order.Count -eq 2000) "Cycle $cycle examined $($order.Count) files."
        Assert ((@($order[0..99]) -join ',') -eq ((1..100 | ForEach-Object { "p$_.dwg" }) -join ',')) "Cycle $cycle did not start with the priority files."
        foreach ($path in $order) { [void]$examined.Add($path) }
    }
    Assert ($examined.Count -eq 5000) "Only $($examined.Count) of 5000 queued files were examined in 3 cycles."
    $small = Get-LibraryExamineOrder -Paths @('x', 'y', 'z') -PriorityCount 1 -Budget 2000 -Folder 'lib'
    Assert (($small -join ',') -eq 'x,y,z') 'A short queue was reordered.'
    # More priority files than the budget: they rotate in three quarters of it, and the other
    # files keep the last quarter (15 of 60) instead of never being examined.
    $script:LibraryQueueCursor = @{}
    $first = Get-LibraryExamineOrder -Paths $paths -PriorityCount 100 -Budget 60 -Folder 'many'
    $second = Get-LibraryExamineOrder -Paths $paths -PriorityCount 100 -Budget 60 -Folder 'many'
    $third = Get-LibraryExamineOrder -Paths $paths -PriorityCount 100 -Budget 60 -Folder 'many'
    Assert ($first[0] -eq 'p1.dwg' -and $first[44] -eq 'p45.dwg' -and $first[45] -eq 'n1.txt' -and $first[59] -eq 'n15.txt') 'The other files did not keep a quarter of the budget.'
    Assert ($second[0] -eq 'p46.dwg' -and $second[45] -eq 'n16.txt' -and $third[9] -eq 'p100.dwg' -and $third[10] -eq 'p1.dwg') 'More priority files than the budget did not rotate.'
    # 2,500 queued drawings and 1,000 other files: every other file is examined within two cycles.
    $script:LibraryQueueCursor = @{}
    $many = New-Object 'System.Collections.Generic.List[string]'
    foreach ($i in 1..2500) { $many.Add("d$i.dwg") }
    foreach ($i in 1..1000) { $many.Add("o$i.txt") }
    $others = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($cycle in 1..2) { foreach ($path in (Get-LibraryExamineOrder -Paths $many -PriorityCount 2500 -Budget 2000 -Folder 'drawings')) { if ($path -like 'o*') { [void]$others.Add($path) } } }
    Assert ($others.Count -eq 1000) "Behind 2,500 drawings only $($others.Count) of 1,000 other files were examined in two cycles."
}
# 8 and 9. Damaged summary is treated as absent; non-ASCII names survive repeated publishing.
& {
    $root = Join-Path $testRoot 'status'
    New-Item -ItemType Directory -Path $root -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $root 'status.json'), '{"Libraries":[{"Id":"other"', (New-Object Text.UTF8Encoding($false)))
    $report = [ordered]@{ Id = 'main'; Name = 'Main'; Status = 'Monitoring'; Stage = ''; CurrentItem = ''; CheckedUtc = ''; LastProgressUtc = '' }
    Publish-LibraryReport -Report $report -Root $root
    $published = Read-LibraryJson (Join-Path $root 'status.json')
    Assert (@($published.Libraries).Count -eq 1 -and $published.Libraries[0].Id -eq 'main') 'Damaged summary was not replaced.'
    $name = 'Projects ' + [char]0x2013 + ' Design'
    $other = [pscustomobject]@{ Id = 'other'; Name = $name; SourceRoot = 'D:\Users\u\contoso\' + $name; Status = 'Monitoring' }
    Save-LibraryJson ([pscustomobject]@{ CheckedUtc = ''; Libraries = @($other) }) (Join-Path $root 'status.json')
    foreach ($round in 1..5) { Publish-LibraryProgress -Report $report -Root $root -Stage 'Reviewing' -Item ('item' + $round) }
    $published = Read-LibraryJson (Join-Path $root 'status.json')
    $row = @($published.Libraries | Where-Object Id -eq 'other')
    Assert ($row.Count -eq 1 -and $row[0].Name -ceq $name -and $row[0].SourceRoot -ceq $other.SourceRoot) ('Name changed after 5 rounds: ' + $row[0].Name)
    [IO.File]::WriteAllText((Join-Path $root 'with-bom.json'), '{"Name":"' + $name + '"}', (New-Object Text.UTF8Encoding($true)))
    Assert ((Read-LibraryJson (Join-Path $root 'with-bom.json')).Name -ceq $name) 'A file with a BOM was misread.'
    # A summary bloated by older versions (1.28 GB seen) is rewritten, not read and carried forward.
    $limit = $script:LibrarySummaryMaxBytes
    try {
        $script:LibrarySummaryMaxBytes = 4KB
        $bloated = [pscustomobject]@{ Id = 'other'; Name = 'Other'; Status = 'Monitoring'; StuckFiles = @('x' * 8KB) }
        Save-LibraryJson ([pscustomobject]@{ CheckedUtc = ''; Libraries = @($bloated) }) (Join-Path $root 'status.json')
        Publish-LibraryReport -Report $report -Root $root
        $summary = Get-Item -LiteralPath (Join-Path $root 'status.json')
        $published = Read-LibraryJson $summary.FullName
        Assert ($summary.Length -lt 4KB -and @($published.Libraries).Count -eq 1 -and $published.Libraries[0].Id -eq 'main') 'Oversized summary was carried forward.'
    } finally { $script:LibrarySummaryMaxBytes = $limit }
}
# 4. The supervisor checks the stop request before its first cycle, and a one-shot check still
#    runs once while paused. The real loop runs with stubbed mappings and cycles.
& {
    $root = Join-Path $testRoot 'loop'
    New-Item -ItemType Directory -Path $root -Force | Out-Null
    $DataRoot = $root
    $script:cycles = 0
    function Get-SyncMappings { return @([pscustomobject]@{ Id = 'lib1'; Name = 'Lib'; SourceRoot = 'C:\odsm-none'; LibraryWebUrl = 'https://contoso.invalid/lib'; Status = 'MappingUnverified' }) }
    function Invoke-LibraryCycle { param($Mapping, $Root, [switch]$CheckWrite) $script:cycles++; return [pscustomobject]@{ Id = $Mapping.Id; Status = 'Monitoring' } }
    [IO.File]::WriteAllText((Join-Path $root 'supervisor.stop'), 'operator 2026-12-10T00:00:00.0000000Z')
    Invoke-LibrarySupervisor -Root $root | Out-Null
    Assert ($script:cycles -eq 0) 'A cycle ran although sync was paused before the supervisor started.'
    $out = @(Invoke-LibrarySupervisor -Root $root -Once)
    Assert ($script:cycles -eq 1 -and $out.Count -eq 1) 'A one-shot check did not run exactly once while sync was paused.'
    # A pause written while the supervisor runs ends the loop before the next library.
    Remove-Item -LiteralPath (Join-Path $root 'supervisor.stop')
    function Get-SyncMappings { return @(1..3 | ForEach-Object { [pscustomobject]@{ Id = "lib$_"; Name = "Lib$_"; SourceRoot = "C:\odsm-none$_"; LibraryWebUrl = "https://contoso.invalid/lib$_"; Status = 'MappingUnverified' } }) }
    function Invoke-LibraryCycle { param($Mapping, $Root, [switch]$CheckWrite) $script:cycles++; [IO.File]::WriteAllText((Join-Path $Root 'supervisor.stop'), 'operator'); return [pscustomobject]@{ Id = $Mapping.Id; Status = 'Monitoring' } }
    function Add-LibraryFileEvents { }
    function Register-LibraryWatchers { }
    function Invoke-LibraryForcedSyncCheck { }
    $script:cycles = 0
    Invoke-LibrarySupervisor -Root $root | Out-Null
    Assert ($script:cycles -eq 1) "A pause during a cycle still ran $($script:cycles) cycles."
}
# 12. Error logs rotate at 5 MB to .1, and each entry still starts with its UTC time.
& {
    $log = Join-Path $testRoot 'logs\supervisor-error.log'
    $script:LibraryLogMaxBytes = 1KB
    try {
        foreach ($i in 1..40) { Add-LibraryLogEntry $log ('{0:u} fault {1} {2}' -f [DateTime]::UtcNow, $i, ('x' * 40)) }
        Assert ((Get-Item -LiteralPath $log).Length -lt 2KB -and (Test-Path -LiteralPath ($log + '.1'))) 'The error log did not rotate.'
        Assert (@(Get-ChildItem -LiteralPath (Split-Path $log) -Filter 'supervisor-error.log*').Count -eq 2) 'Rotation kept more than one older file.'
        Assert ([IO.File]::ReadAllText($log) -match '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\dZ fault') 'A log entry does not start with its UTC time.'
    } finally { $script:LibraryLogMaxBytes = 5MB }
}
# 14. A worker that returns no result keeps the verified baseline; results are applied to a
#     long queue in one pass (a per-path filter of 20,000 paths took minutes).
& {
    $known = @{ ETag = 'e1'; Signature = '1|2' }
    $fallback = Select-LibraryWorkerResult -Output @('noise') -Path 'a.dwg' -KnownEntry $known
    Assert ($fallback.Failed -eq 1 -and $fallback.FileTracked -and [object]::ReferenceEquals($fallback.FileEntry, $known)) 'A worker without a result dropped the verified baseline.'
    function Invoke-CloudPathRepair { }
    function Set-CloudThrottleStore { param($Store) }
    $DataRoot = $testRoot
    $results = @(Invoke-LibraryTransfers -Target @{} -Work @([pscustomobject]@{ Path = 'a.dwg'; KnownEntry = $known }) -Threads 1)
    Assert ($results.Count -eq 1 -and [object]::ReferenceEquals($results[0].FileEntry, $known)) 'The inline worker path dropped the verified baseline.'
    $state = @{ Files = [hashtable]::new([StringComparer]::OrdinalIgnoreCase); PendingPaths = @(1..20000 | ForEach-Object { "q\f$_.pdf" }); ReviewPaths = @(); ReviewReasons = @{}; HandoffSince = @{} }
    $results = @(foreach ($i in 1..2000) {
        if ($i % 2) { [pscustomobject]@{ Path = "q\f$i.pdf"; Pushed = 1; Pulled = 0; Deferred = 0; Failed = 0; Errors = @(); FileTracked = $true; FileEntry = @{} } }
        else { [pscustomobject]@{ Path = "q\f$i.pdf"; Pushed = 0; Pulled = 0; Deferred = 0; Failed = 1; Errors = @('timeout'); FileTracked = $false; FileEntry = $null } }
    })
    $report = [ordered]@{ Id = 'lib'; Pushed = 0; Pulled = 0 }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    Complete-LibraryWork -State $state -Results $results -Report $report -CloudMissing ([pscustomobject]@{ Since = @{}; Changed = $false }) -Errors (New-Object 'System.Collections.Generic.List[string]')
    $seconds = $timer.Elapsed.TotalSeconds
    Assert ($seconds -lt 3) "Applying 2,000 results to a 20,000-file queue took $seconds seconds."
    Assert (@($state.PendingPaths).Count -eq 19000 -and $state.PendingPaths[0] -eq 'q\f2001.pdf' -and $state.PendingPaths[-1] -eq 'q\f2000.pdf') 'Finished paths did not leave the queue, or failures did not go to the back.'
    # Clearing 2,000 reviews whose copies now match removes them from a 20,000-file queue in one pass.
    function Write-CloudLog { }
    function Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\odsm-none\' + $RelativePath }
    function Get-CloudLocalFileItemIfPresent { return [pscustomobject]@{ PSIsContainer = $false; Name = 'x' } }
    function Test-LocalContentPresent { return $true }
    function Test-LibraryFileBusy { return $false }
    function Get-RemoteItem { return @{ file = @{} } }
    function Test-RemoteMatchesLocal { return $true }
    function Get-CloudLocalSignature { return '1|2' }
    function Get-CloudFileHash { return @{ Hash = 'H' } }
    function New-CloudFileStateEntry { return @{} }
    $reviews = @(1..2000 | ForEach-Object { "r\f$_.pdf" })
    $reasons = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($path in $reviews) { $reasons[$path] = 'Local and cloud versions both changed; manual conflict review required.' }
    $state = @{ Files = @{}; PendingPaths = @(@(1..20000 | ForEach-Object { "q\f$_.pdf" }) + $reviews); ReviewPaths = $reviews; ReviewReasons = $reasons }
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $cleared = Update-LibraryReviewPaths -Target @{} -State $state -Folder 'clear' -MaxPaths 2000 -MaxSeconds 120
    $seconds = $timer.Elapsed.TotalSeconds
    Assert ($cleared -eq 2000 -and @($state.ReviewPaths).Count -eq 0 -and @($state.PendingPaths).Count -eq 20000) "Cleared $cleared reviews; the queue or review list kept them."
    Assert ($seconds -lt 6) "Clearing 2,000 reviews against a 20,000-file queue took $seconds seconds."
}
# 3, 4 and 11. Manual actions: review-only resolve, supervisor mutex held for the whole action,
# and -KeepSyncPaused leaves sync paused for the next file of a batch. (Who owns a pause is
# tested in Test-DashboardForced.) The Run key is never touched: the registry calls are stubbed.
& {
    $tokens = $null; $errors = $null
    $ui = [Management.Automation.Language.Parser]::ParseFile((Join-Path $testSourceRoot 'Manage-OneDriveSyncMonitorUi.ps1'), [ref]$tokens, [ref]$errors)
    Assert ($errors.Count -eq 0) 'Manage-OneDriveSyncMonitorUi.ps1 does not parse.'
    Assert ($ui.ParamBlock.Parameters.Name.VariablePath.UserPath -contains 'KeepSyncPaused') 'KeepSyncPaused parameter is missing.'
    $wanted = @('Suspend-SyncForInteractiveAction', 'Resume-SyncAfterInteractiveAction', 'Assert-InteractiveReviewPath', 'Enter-InteractivePause', 'Read-StopRequest', 'Write-AtomicText')
    foreach ($function in $ui.FindAll({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] }, $false)) {
        if ($function.Name -in $wanted) { . ([scriptblock]::Create($function.Extent.Text)) }
    }
    foreach ($name in $wanted) { Assert (Test-Path "Function:\$name") "Helper function $name is missing." }
    # 3. Only review items can be resolved by hand.
    $state = @{ PendingPaths = @('changed.dwg'); ReviewPaths = @('Folder\Review.dwg') }
    Assert-InteractiveReviewPath -State $state -Path 'folder\review.dwg'
    $failure = ''
    try { Assert-InteractiveReviewPath -State $state -Path 'changed.dwg' } catch { $failure = $_.Exception.Message }
    Assert ($failure -like 'File is no longer waiting for review*refresh and check it again.') 'A queued (changed) file was accepted for a manual overwrite.'

    function Write-Host {}
    function Test-MutexFree([string]$Name) {
        $shell = [powershell]::Create()
        [void]$shell.AddScript({
            param($n)
            $m = New-Object Threading.Mutex($false, $n); $got = $false
            try { try { $got = $m.WaitOne(0) } catch [Threading.AbandonedMutexException] { $got = $true }; if ($got) { $m.ReleaseMutex() }; $got }
            finally { $m.Dispose() }
        }).AddArgument($Name)
        # BeginInvoke runs on another thread: a mutex is reentrant on the thread that holds it.
        try { return [bool](@($shell.EndInvoke($shell.BeginInvoke()))[0]) } finally { $shell.Dispose() }
    }
    $stopPath = Join-Path $testRoot 'ui\supervisor.stop'
    $runKey = 'HKCU:\Software\OdsmSupervisorTest-unused'
    $pauseOwner = $PID
    $interactiveMutexName = 'Local\OdsmSupervisorTest-' + [guid]::NewGuid().ToString('N')
    $script:calls = New-Object 'System.Collections.Generic.List[string]'
    $script:registered = 'powershell.exe -File MultiLibrarySync.ps1'
    function Get-ItemProperty { if ($script:registered) { return [pscustomobject]@{ OneDriveMultiLibrarySync = $script:registered } } }
    function Remove-ItemProperty { $script:registered = '' }
    # MultiLibrarySync.ps1 -Disable writes an operator pause; -Enable removes the pause.
    $sync = {
        param([switch]$Disable, [switch]$Enable)
        if ($Disable) { $script:calls.Add('Disable'); $script:registered = ''; Write-AtomicText $stopPath 'operator 2026-12-10T01:00:00.0000000Z' }
        if ($Enable) { $script:calls.Add('Enable' + $(if (-not (Test-MutexFree $interactiveMutexName)) { '-while-mutex-held' })); $script:registered = 'x'; Remove-Item -LiteralPath $stopPath -ErrorAction SilentlyContinue }
    }
    function Get-Stop { if (Test-Path -LiteralPath $stopPath) { [IO.File]::ReadAllText($stopPath) } else { '' } }

    # Sync running, -KeepSyncPaused: the mutex is held during the action, and the finally
    # releases it without restarting sync; the pause stays for the next file.
    Suspend-SyncForInteractiveAction
    Assert (-not (Test-MutexFree $interactiveMutexName)) 'Supervisor mutex was released before the manual action ran.'
    Assert ((Get-Stop) -like "interactive $PID *") 'The action did not pause sync as an interactive pause.'
    Resume-SyncAfterInteractiveAction -KeepPaused $true
    Assert (Test-MutexFree $interactiveMutexName) 'Supervisor mutex was not released after the action.'
    Assert ($script:calls.Count -eq 0 -and (Get-Stop) -like "interactive $PID *") ('KeepSyncPaused still restarted sync: ' + ($script:calls -join ','))
    # Sync running, no switch: released, then sync is restarted.
    Remove-Item -LiteralPath $stopPath; $script:registered = 'x'
    Suspend-SyncForInteractiveAction
    Resume-SyncAfterInteractiveAction -KeepPaused $false
    Assert (Test-MutexFree $interactiveMutexName) 'Supervisor mutex was not released before sync restarted.'
    Assert (($script:calls -join ',') -eq 'Enable' -and -not (Get-Stop)) ('Sync was not restarted after the mutex was released: ' + ($script:calls -join ','))
    # Sync paused by the operator before the action: unchanged with or without the switch.
    $script:calls.Clear(); $script:registered = ''
    Write-AtomicText $stopPath 'operator 2026-12-10T01:00:00.0000000Z'
    Suspend-SyncForInteractiveAction; Resume-SyncAfterInteractiveAction -KeepPaused $true
    Suspend-SyncForInteractiveAction; Resume-SyncAfterInteractiveAction -KeepPaused $false
    Assert ($script:calls.Count -eq 0 -and (Get-Stop) -like 'operator *') 'A paused sync was restarted by a manual action.'
    # Sync off without a pause file: paused the way the operator would, and never turned on.
    Remove-Item -LiteralPath $stopPath
    Suspend-SyncForInteractiveAction; Resume-SyncAfterInteractiveAction -KeepPaused $false
    Assert (($script:calls -join ',') -eq 'Disable' -and (Get-Stop) -like 'operator *') ('Sync that was off was turned on: ' + ($script:calls -join ','))
}
}
finally { try { [IO.Directory]::Delete('\\?\' + $testRoot, $true) } catch { } }
'PASS: supervisor fixes (long-path busy check, batched review/queue lists, stale mapping entries, review and queue rotation with a quarter kept for other files, damaged and UTF-8 status files, stop file before the first cycle and between libraries, log rotation, worker fallback and batched result removal, manual action mutex/review/KeepSyncPaused).'
