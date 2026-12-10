param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
# Every write goes to a temporary folder. The engine keeps its log, recovery folder and pull
# journal under LOCALAPPDATA, so that is redirected before the engine is loaded. No scenario
# reaches Microsoft Graph: Invoke-CloudGraph or Invoke-MgGraphRequest is a stub everywhere,
# and the transfer scenarios talk to a TCP listener on 127.0.0.1.
$scratch = Join-Path $env:TEMP ('OdsmCloudEngine-' + [guid]::NewGuid().ToString('N'))
$savedLocalAppData = $env:LOCALAPPDATA
$env:LOCALAPPDATA = Join-Path $scratch 'appdata'
New-Item -ItemType Directory -Path $env:LOCALAPPDATA -Force | Out-Null
# Dot-sourcing the engine resets $SourceRoot (a parameter of the engine script).
$engineRoot = $SourceRoot
. (Join-Path $engineRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
$workerSession = New-LibrarySessionState -NoGraph
$script:realSave = ${function:Save-CloudState}

function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function New-HttpFailure([int]$Status, $RetryAfter = $null) {
    $exception = [InvalidOperationException]::new("HTTP $Status")
    $exception | Add-Member NoteProperty ResponseStatusCode $Status
    if ($null -ne $RetryAfter) { $exception | Add-Member NoteProperty Response ([pscustomobject]@{ Headers = @{ 'Retry-After' = [string]$RetryAfter } }) }
    return $exception
}
function Get-FileTail([string]$Path, [int]$Count) {
    if (-not [IO.File]::Exists($Path)) { return '(no file)' }
    $stream = [IO.File]::OpenRead($Path)
    try {
        $buffer = New-Object byte[] $Count
        [void]$stream.Seek(-$Count, [IO.SeekOrigin]::End)
        [void]$stream.Read($buffer, 0, $Count)
        return [Text.Encoding]::ASCII.GetString($buffer)
    }
    finally { $stream.Dispose() }
}
function Set-TestLogSize([string]$Path, [string]$Marker) {
    $stream = [IO.File]::Create($Path)
    try {
        $stream.SetLength(5MB)
        [void]$stream.Seek(0, [IO.SeekOrigin]::End)
        $bytes = [Text.Encoding]::ASCII.GetBytes($Marker)
        $stream.Write($bytes, 0, $bytes.Length)
    }
    finally { $stream.Dispose() }
}
function Test-SameSet($Actual, $Expected) {
    $actualList = @($Actual | ForEach-Object { [string]$_ })
    $expectedList = @($Expected)
    if ($actualList.Count -ne $expectedList.Count) { return $false }
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([string[]]$actualList, [StringComparer]::OrdinalIgnoreCase)
    if ($set.Count -ne $actualList.Count) { return $false }
    foreach ($path in $expectedList) { if (-not $set.Contains($path)) { return $false } }
    return $true
}
function Start-TestRunspace([string]$Script, [hashtable]$Parameters) {
    $runspace = [runspacefactory]::CreateRunspace($workerSession)
    $runspace.Open()
    $shell = [powershell]::Create()
    $shell.Runspace = $runspace
    [void]$shell.AddScript($Script)
    foreach ($name in $Parameters.Keys) { [void]$shell.AddParameter($name, $Parameters[$name]) }
    return [pscustomobject]@{ Shell = $shell; Runspace = $runspace; Handle = $shell.BeginInvoke() }
}
function Receive-TestRunspace($Job) {
    try {
        $output = $Job.Shell.EndInvoke($Job.Handle)
        if ($Job.Shell.Streams.Error.Count) { throw $Job.Shell.Streams.Error[0].Exception }
        return $output
    }
    finally { $Job.Shell.Dispose(); $Job.Runspace.Dispose() }
}
# A minimal HTTP server on 127.0.0.1 that answers each connection with the next canned reply.
$httpServer = {
    param($Listener, $Replies, $Seen)
    foreach ($reply in $Replies) {
        $client = $Listener.AcceptTcpClient()
        try {
            $stream = $client.GetStream()
            $reader = New-Object IO.StreamReader($stream, [Text.Encoding]::ASCII, $false, 4096, $true)
            $requestLine = $reader.ReadLine()
            $length = 0; $range = ''; $expectContinue = $false
            while ($true) {
                $line = $reader.ReadLine()
                if ([string]::IsNullOrEmpty($line)) { break }
                if ($line -match '^Content-Length:\s*(\d+)') { $length = [int]$Matches[1] }
                if ($line -match '^Content-Range:\s*(.+)$') { $range = $Matches[1] }
                if ($line -match '^Expect:\s*100-continue') { $expectContinue = $true }
            }
            if ($expectContinue) { $continue = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 100 Continue`r`n`r`n"); $stream.Write($continue, 0, $continue.Length) }
            $body = New-Object char[] ([Math]::Max(1, $length)); $read = 0
            while ($read -lt $length) { $count = $reader.Read($body, $read, $length - $read); if ($count -le 0) { break }; $read += $count }
            [void]$Seen.Add(($requestLine + ' ' + $range).Trim())
            $bytes = [Text.Encoding]::ASCII.GetBytes($reply)
            $stream.Write($bytes, 0, $bytes.Length)
            $stream.Flush()
        }
        finally { $client.Close() }
    }
}
function Start-TestHttpServer([string[]]$Replies) {
    $listener = [Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback, 0)
    $listener.Start()
    $seen = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.Open()
    $shell = [powershell]::Create()
    $shell.Runspace = $runspace
    [void]$shell.AddScript($httpServer.ToString()).AddParameter('Listener', $listener).AddParameter('Replies', $Replies).AddParameter('Seen', $seen)
    return [pscustomobject]@{ Port = $listener.LocalEndpoint.Port; Seen = $seen; Listener = $listener; Shell = $shell; Runspace = $runspace; Handle = $shell.BeginInvoke() }
}
function Stop-TestHttpServer($Server) {
    $Server.Listener.Stop()
    try { [void]$Server.Shell.EndInvoke($Server.Handle) } catch { }
    $Server.Shell.Dispose(); $Server.Runspace.Dispose()
}
function New-TestFeed([int]$Pages, [int]$PerPage = 5) {
    # Tracked files t1..tN; every third one changed in the cloud (eTag e2). From page 2 on, a
    # changed item of the previous page is listed again, as delta may do.
    $feed = @{}
    for ($page = 1; $page -le $Pages; $page++) {
        $items = New-Object 'System.Collections.Generic.List[object]'
        for ($index = 1; $index -le $PerPage; $index++) {
            $number = ($page - 1) * $PerPage + $index
            $items.Add([pscustomobject]@{ id = "id-$number"; name = "t$number.txt"; eTag = $(if ($number % 3 -eq 0) { 'e2' } else { 'e1' })
                size = 1; file = [pscustomobject]@{}; parentReference = [pscustomobject]@{ id = 'root-id' } })
        }
        if ($page -gt 1) {
            $repeat = @((($page - 2) * $PerPage + 1)..(($page - 1) * $PerPage) | Where-Object { $_ % 3 -eq 0 })[0]
            $items.Add([pscustomobject]@{ id = "id-$repeat"; name = "t$repeat.txt"; eTag = 'e2'; size = 1; file = [pscustomobject]@{}; parentReference = [pscustomobject]@{ id = 'root-id' } })
        }
        $feed[$page] = $items.ToArray()
    }
    return $feed
}
function Get-ExpectedChanges([int]$UpTo) { return @(for ($number = 3; $number -le $UpTo; $number += 3) { "t$number.txt" }) }
function New-TestDrainState([int]$Count) {
    $state = Read-CloudState -Path (Join-Path $scratch ('absent-' + [guid]::NewGuid().ToString('N') + '.json'))
    for ($number = 1; $number -le $Count; $number++) { $state.Files["t$number.txt"] = @{ RemoteId = "id-$number"; ETag = 'e1' } }
    return $state
}
# Stubs for the drain scenarios; dot-source inside a scenario block.
$feedStubs = {
    $script:served = New-Object 'System.Collections.Generic.List[int]'
    $script:saves = 0
    $script:logs = New-Object 'System.Collections.Generic.List[string]'
    $script:failOnPage = 0
    $script:pageDelayMs = 0
    $script:snapshotFolder = ''
    function Invoke-CloudGraph {
        param($Method, $Uri, $ShouldStop)
        $number = if ($Uri -match '/page/(\d+)$') { [int]$Matches[1] } else { 1 }
        $script:served.Add($number)
        if ($script:failOnPage -eq $number) { throw (New-HttpFailure 403) }
        if ($script:pageDelayMs) { [Threading.Thread]::Sleep($script:pageDelayMs) }
        $page = [ordered]@{ value = $script:feed[$number] }
        if ($number -lt $script:feed.Count) { $page['@odata.nextLink'] = "https://feed.invalid/page/$($number + 1)" }
        else { $page['@odata.deltaLink'] = 'https://feed.invalid/delta/after' }
        return [pscustomobject]$page
    }
    function Save-CloudState {
        param($State, $Path)
        $script:saves++
        if ($script:snapshotFolder) { & $script:realSave -State $State -Path (Join-Path $script:snapshotFolder ('{0:D3}.json' -f $script:saves)) }
    }
    function Write-CloudLog { param($Message) $script:logs.Add([string]$Message) }
}
$feedConfig = @{ DriveId = 'd'; SourceRoot = 'C:\library' }

# A pull run in a child process that is killed at a chosen step (see Invoke-InterruptedPull).
$pullChild = @'
param([string]$Job)
$ErrorActionPreference = 'Stop'
$settings = [IO.File]::ReadAllText($Job) | ConvertFrom-Json
$env:LOCALAPPDATA = $settings.AppData
. (Join-Path $settings.SourceRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
$worker = {
    param($Root, $Signals, $Mode, $Relative)
    function Write-CloudLog { }
    function Send-Ready { [IO.File]::WriteAllText((Join-Path $Signals ([guid]::NewGuid().ToString('N') + '.ready')), $Relative) }
    function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
    function Get-RemoteItem {
        if ($Mode -eq 'BeforeRename') { Send-Ready; Start-Sleep -Seconds 600 }
        return [pscustomobject]@{ id = 'r'; eTag = 'e'; size = 5; file = [pscustomobject]@{} }
    }
    function Save-CloudPrePullBackup { Send-Ready; Start-Sleep -Seconds 600 }
    $remote = [pscustomobject]@{ id = 'r'; eTag = 'e'; size = 5; file = [pscustomobject]@{} }
    Invoke-CloudPullFile -Config @{ SourceRoot = $Root; DriveId = 'd' } -RelativePath $Relative -RemoteItem $remote -KeepLocalBackup:($Mode -eq 'AfterReplace')
}
$paths = @($settings.Paths)
$pool = [runspacefactory]::CreateRunspacePool(1, $paths.Count, (New-LibrarySessionState -NoGraph), $Host)
$pool.Open()
$shells = foreach ($relative in $paths) {
    $shell = [powershell]::Create()
    $shell.RunspacePool = $pool
    [void]$shell.AddScript($worker.ToString()).AddParameter('Root', $settings.Root).AddParameter('Signals', $settings.Signals).AddParameter('Mode', $settings.Mode).AddParameter('Relative', $relative)
    [void]$shell.BeginInvoke()
    $shell
}
while ($true) {
    foreach ($shell in $shells) {
        if ($shell.Streams.Error.Count -gt 0 -or [string]$shell.InvocationStateInfo.State -in @('Completed', 'Failed')) {
            [IO.File]::WriteAllText((Join-Path $settings.Signals 'error.txt'), (($shell.Streams.Error | Out-String) + [string]$shell.InvocationStateInfo.Reason))
            exit 1
        }
    }
    Start-Sleep -Milliseconds 200
}
'@
$pullChildPath = Join-Path $scratch 'pull-child.ps1'
$pullRoot = Join-Path $scratch 'pull-root'
function Invoke-InterruptedPull([string]$Mode, [string[]]$Paths) {
    # Mode BeforeRename stops each pull after its download, before File.Replace; AfterReplace
    # stops a keep-cloud pull after File.Replace, before the backup reaches the recovery
    # folder. The child is then killed, so no finally block of the pull runs.
    $signals = Join-Path $scratch ('signals-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $signals | Out-Null
    $job = Join-Path $signals 'job.json'
    $settings = @{ SourceRoot = $engineRoot; AppData = $env:LOCALAPPDATA; Root = $pullRoot; Signals = $signals; Mode = $Mode; Paths = @($Paths) }
    [IO.File]::WriteAllText($job, (ConvertTo-Json $settings))
    $child = Start-Process -FilePath 'powershell.exe' -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Job "{1}"' -f $pullChildPath, $job) -PassThru -NoNewWindow -RedirectStandardOutput (Join-Path $signals 'out.txt') -RedirectStandardError (Join-Path $signals 'err.txt')
    try {
        $deadline = [DateTime]::UtcNow.AddSeconds(180)
        while (@([IO.Directory]::GetFiles($signals, '*.ready')).Count -lt $Paths.Count) {
            if ([IO.File]::Exists((Join-Path $signals 'error.txt'))) { throw ('Pull child failed: ' + [IO.File]::ReadAllText((Join-Path $signals 'error.txt'))) }
            if ($child.HasExited) { $child.WaitForExit(); throw ('Pull child exited before it reached the step to interrupt: ' + [IO.File]::ReadAllText((Join-Path $signals 'err.txt')) + [IO.File]::ReadAllText((Join-Path $signals 'out.txt'))) }
            if ([DateTime]::UtcNow -gt $deadline) { throw 'Pull child did not reach the step to interrupt.' }
            Start-Sleep -Milliseconds 100
        }
    }
    finally {
        if (-not $child.HasExited) { Stop-Process -Id $child.Id -Force }
        $child.WaitForExit()
    }
}

$scenarios = 0
try {
    [IO.File]::WriteAllText($pullChildPath, $pullChild)

    # C3. Configuration in UTF-8, with or without a BOM, keeps Vietnamese letters and en dashes.
    & {
        # "Du an - Phong Ky thuat" with its Vietnamese marks and an en dash, from code points.
        $name = 'D' + [char]0x1EF1 + ' ' + [char]0x00E1 + 'n ' + [char]0x2013 + ' Ph' + [char]0x00F2 + 'ng K' + [char]0x1EF9 + ' thu' + [char]0x1EAD + 't'
        $root = Join-Path $scratch $name
        New-Item -ItemType Directory -Path $root | Out-Null
        $json = '{"SourceRoot":"' + $root.Replace('\', '\\') + '","DriveId":"d","TenantId":"t","Account":"user@example.invalid"}'
        foreach ($bom in @($false, $true)) {
            $ConfigPath = Join-Path $scratch "config-bom-$bom.json"
            [IO.File]::WriteAllText($ConfigPath, $json, (New-Object Text.UTF8Encoding($bom)))
            $config = Get-CloudConfig
            Assert ($config.SourceRoot -ceq $root) "UTF-8 config (BOM $bom) was read as '$($config.SourceRoot)'."
        }
    }
    $scenarios++

    # C7. The log moves to .1 at 5 MB; the next rotation replaces .1.
    & {
        $log = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup.log'
        New-Item -ItemType Directory -Path (Split-Path -Parent $log) -Force | Out-Null
        Set-TestLogSize $log 'FIRST-5MB'
        Write-CloudLog 'line after the first rotation'
        Assert ((Get-FileTail ($log + '.1') 9) -eq 'FIRST-5MB') 'A 5 MB log was not moved to .1.'
        Assert ((Get-Item -LiteralPath $log).Length -lt 1KB -and [IO.File]::ReadAllText($log).Contains('line after the first rotation')) 'The new line did not start a fresh log.'
        Set-TestLogSize $log 'SECOND-5MB'
        Write-CloudLog 'line after the second rotation'
        Assert ((Get-FileTail ($log + '.1') 10) -eq 'SECOND-5MB') 'The second rotation did not replace .1.'
        Assert (@(Get-ChildItem -LiteralPath (Split-Path -Parent $log) -Filter 'cloud-backup.log*' -Force).Count -eq 2) 'Rotation left files other than the log and .1.'
        Write-CloudLog 'line below the limit'
        $text = [IO.File]::ReadAllText($log)
        Assert ((Get-FileTail ($log + '.1') 10) -eq 'SECOND-5MB' -and $text.Contains('line after the second rotation') -and $text.Contains('line below the limit')) 'A log below 5 MB was rotated.'

        # Sixteen workers reach the limit together: one rotation, no line lost. Without the lock
        # this load lost a few lines in 3,200 to sharing violations.
        Set-TestLogSize $log 'THIRD-5MB'
        $writer = "param(`$Worker) foreach (`$line in 1..200) { Write-CloudLog ('worker {0} line {1}' -f `$Worker, `$line) }"
        $jobs = foreach ($worker in 1..16) { Start-TestRunspace -Script $writer -Parameters @{ Worker = $worker } }
        foreach ($job in $jobs) { $null = Receive-TestRunspace $job }
        $lines = @([IO.File]::ReadAllLines($log) | Where-Object { $_ -match 'worker \d+ line \d+$' })
        Assert ((Get-FileTail ($log + '.1') 9) -eq 'THIRD-5MB' -and $lines.Count -eq 3200) "Concurrent rotation kept '$(Get-FileTail ($log + '.1') 9)' in .1 and $($lines.Count) of 3200 lines."
    }
    $scenarios++

    # C2. A save killed inside File.Replace leaves no live state file: .last-good is loaded and
    # put back. A state file moved away on purpose (no temporary file) is not resurrected.
    & {
        $script:logs = @()
        function Write-CloudLog { param($Message) $script:logs += @($Message) }
        $folder = Join-Path $scratch 'c2'
        $path = Join-Path $folder 'state.json'
        $state = Read-CloudState -Path $path
        $state.LastFailure = 'first'; Save-CloudState -State $state -Path $path
        $state.LastFailure = 'second'; Save-CloudState -State $state -Path $path
        $lastGood = $path + '.last-good'
        [IO.File]::Delete($lastGood)
        [IO.File]::Move($path, $lastGood)
        [IO.File]::WriteAllText((Join-Path $folder ('.state.json.' + [guid]::NewGuid().ToString('N') + '.tmp')), '{"LastFailure":"third"}')
        $loaded = Read-CloudState -Path $path
        Assert ($loaded.LastFailure -eq 'second') "A missing live state did not load .last-good ('$($loaded.LastFailure)')."
        Assert ((Read-CloudStateDocument -Path $path).LastFailure -eq 'second') 'The previous copy was not put back under the live name.'
        Assert ([IO.File]::Exists($lastGood)) 'Restoring consumed the .last-good copy.'
        Assert (@($script:logs | Where-Object { $_ -like 'WARN*missing after an interrupted save*' }).Count -eq 1) 'Loading .last-good was not logged.'

        $moved = Join-Path $scratch 'c2-moved\state.json'
        $other = Read-CloudState -Path $moved
        $other.LastFailure = 'another library'
        Save-CloudState -State $other -Path $moved
        Save-CloudState -State $other -Path $moved
        [IO.File]::Move($moved, $moved + '.archived')
        $fresh = Read-CloudState -Path $moved
        Assert (-not $fresh.LastFailure -and $fresh.Files.Count -eq 0 -and -not [IO.File]::Exists($moved)) 'A state file moved away on purpose came back from .last-good.'
    }
    $scenarios++

    # C10. Audit gaps: the good copy is copied back over a damaged live file, JSON is flushed
    # to disk before File.Replace, and keep-cloud keeps the replaced local file.
    & {
        function Write-CloudLog { }
        $path = Join-Path $scratch 'c10\state.json'
        $state = Read-CloudState -Path $path
        $state.LastFailure = 'first'; Save-CloudState -State $state -Path $path
        $state.LastFailure = 'second'; Save-CloudState -State $state -Path $path
        [IO.File]::WriteAllBytes($path, (New-Object byte[] 4096))
        $null = Read-CloudState -Path $path
        $live = try { (Read-CloudStateDocument -Path $path).LastFailure } catch { 'unreadable' }
        Assert ($live -eq 'first') "The good copy was not copied back over the damaged live file (live file: $live)."

        # A flush to disk cannot be observed from a test without cutting the power, so this
        # one is checked in the source: both JSON writers flush the file before the replace.
        $writer = (Get-Command Write-CloudJsonFile).Definition
        $native = (Get-Command Initialize-CloudJsonWriter).Definition
        Assert ($writer -match '\.Flush\(\$true\)' -and $native -match 'stream\.Flush\(true\);') 'A JSON writer no longer flushes to disk before File.Replace.'

        function Test-CloudServerPathSupported { return $true }
        function Invoke-CloudGraph { throw 'Graph is not available in this test.' }
        $root = Join-Path $scratch 'c10-root'
        New-Item -ItemType Directory -Path (Join-Path $root 'docs') -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $root 'docs\plan.txt'), 'local work')
        $remote = [pscustomobject]@{ id = 'r-plan'; eTag = 'e-plan'; size = 5; file = [pscustomobject]@{} }
        function Get-RemoteItem { return $remote }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
        $StatePath = Join-Path $scratch 'c10-state\state.json'
        $result = Invoke-CloudPathRepair -Config @{ SourceRoot = $root; DriveId = 'd' } -RelativePath 'docs\plan.txt' -ResolveWith Cloud
        Assert ($result.Pulled -eq 1 -and $result.Failed -eq 0) "Keep-cloud failed: $($result.Errors -join '; ')"
        Assert ([IO.File]::ReadAllText((Join-Path $root 'docs\plan.txt')) -eq 'cloud') 'Keep-cloud did not write the cloud version.'
        $kept = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\recovery') -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'plan.txt' })
        Assert ($kept.Count -eq 1 -and [IO.File]::ReadAllText($kept[0].FullName) -eq 'local work') 'Keep-cloud did not keep the replaced local file in the recovery folder.'
    }
    $scenarios++

    # C8. A local file with no baseline and no cloud item: review by default; with
    # -DeferMissingRemote it waits for OneDrive and changes nothing.
    & {
        function Write-CloudLog { }
        function Test-CloudServerPathSupported { return $true }
        function Invoke-CloudGraph { throw 'Graph is not available in this test.' }
        function Get-RemoteItem { return $null }
        $script:sent = 0; $script:saved = 0
        function Send-CloudFile { $script:sent++; throw 'stub upload' }
        function Save-CloudState { $script:saved++ }
        $root = Join-Path $scratch 'c8-root'
        New-Item -ItemType Directory -Path (Join-Path $root 'docs') -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $root 'docs\local.txt'), 'only here')
        $config = @{ SourceRoot = $root; DriveId = 'd' }
        $StatePath = Join-Path $scratch 'c8-state\state.json'

        $plain = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\local.txt'
        Assert ($plain.Failed -eq 1 -and $plain.Action -eq '' -and [string]$plain.Errors[0] -eq 'docs\local.txt: Local-only file has no verified baseline; use an explicit migration review before upload.') "Untracked local-only file without the switch: $($plain | ConvertTo-Json -Compress)"
        Assert ((Test-LibraryReviewRequired ([string]$plain.Errors[0])) -and $script:saved -eq 1 -and $script:sent -eq 0) 'Untracked local-only file did not go to review.'

        $script:saved = 0
        foreach ($noSave in @($false, $true)) {
            $waiting = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\local.txt' -DeferMissingRemote -NoStateSave:$noSave
            Assert ($waiting.Action -eq 'WaitingForOneDrive' -and $waiting.Failed -eq 0 -and @($waiting.Errors).Count -eq 0 -and $waiting.Deferred -eq 0 -and
                $waiting.Pushed -eq 0 -and -not $waiting.FileTracked -and $null -eq $waiting.FileEntry) "Deferred missing remote (NoStateSave $noSave): $($waiting | ConvertTo-Json -Compress)"
        }
        Assert ($script:sent -eq 0 -and $script:saved -eq 0) 'Waiting for OneDrive uploaded or saved state.'

        $created = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\local.txt' -DeferMissingRemote -AutoCreateIfRemoteMissing -NoStateSave
        Assert ($script:sent -eq 1 -and $created.Action -eq '') 'AutoCreateIfRemoteMissing no longer takes precedence over -DeferMissingRemote.'

        # A5. A tracked file whose cloud copy was deleted or renamed waits for OneDrive too, and
        # keeps its baseline; without the switch it goes to review. It is never uploaded.
        [IO.File]::WriteAllText((Join-Path $root 'docs\tracked.txt'), 'tracked here')
        $known = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature (Get-Item -LiteralPath (Join-Path $root 'docs\tracked.txt'))) -RemoteItem ([pscustomobject]@{ id = 'i1'; eTag = 'e1' }) -ContentHash 'H'
        $script:sent = 0; $script:saved = 0
        foreach ($create in @($false, $true)) {
            $waiting = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\tracked.txt' -DeferMissingRemote -AutoCreateIfRemoteMissing:$create -NoStateSave -KnownEntry $known
            Assert ($waiting.Action -eq 'WaitingForOneDrive' -and $waiting.Failed -eq 0 -and $waiting.Pushed -eq 0 -and $waiting.FileTracked -and [object]::ReferenceEquals($waiting.FileEntry, $known)) "Tracked file, cloud copy missing (AutoCreate $create): $($waiting | ConvertTo-Json -Compress -Depth 3)"
        }
        $review = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\tracked.txt' -NoStateSave -KnownEntry $known
        Assert ($review.Failed -eq 1 -and (Test-LibraryReviewRequired ([string]$review.Errors[0])) -and [string]$review.Errors[0] -match 'deleted independently') "Tracked file without the switch: $($review | ConvertTo-Json -Compress -Depth 3)"
        Assert ($script:sent -eq 0 -and $script:saved -eq 0) 'A tracked file whose cloud copy is gone was uploaded or saved.'
    }
    $scenarios++

    # C1. A new large file asks for conflictBehavior=fail. When the service refuses that body
    # (HTTP 400), the request is repeated exactly as before (empty body, no headers) for the
    # rest of the process, and the name is looked up before the last chunk.
    & {
        $script:logs = @()
        function Write-CloudLog { param($Message) $script:logs += @($Message) }
        function Ensure-RemoteFolder { return 'parent' }
        function Assert-CloudUploadedName { }
        $script:posts = @(); $script:chunks = 0; $script:cancelled = @(); $script:lookups = 0
        $script:rejectBody = $false; $script:existing = $null; $script:lookupFails = $false
        function Invoke-CloudGraph {
            param($Method, $Uri, $Body, $Headers)
            $script:posts += @([pscustomobject]@{ Method = $Method; Uri = $Uri; Body = $Body; Headers = @{} + $Headers })
            if ($null -ne $Body -and $script:rejectBody) { throw (New-HttpFailure 400) }
            return @{ uploadUrl = 'https://upload.invalid/session-' + $script:posts.Count }
        }
        function Send-CloudChunk { $script:chunks++; return [pscustomobject]@{ id = 'new'; name = 'file.bin' } }
        function Remove-CloudUploadSession { param($UploadUrl) $script:cancelled += @($UploadUrl) }
        function Get-RemoteChildItem {
            $script:lookups++
            if ($script:lookupFails) { throw (New-HttpFailure 503) }
            return $script:existing
        }
        $file = Join-Path $scratch 'c1-upload.bin'
        [IO.File]::WriteAllBytes($file, [byte[]](1, 2, 3))
        $conflictBody = '{"item":{"@microsoft.graph.conflictBehavior":"fail"}}'
        $script:CloudSessionConflictBodyRejected = $false

        $uploaded = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $file -RemoteItem $null -CreateOnly
        Assert ($uploaded.id -eq 'new' -and $script:posts.Count -eq 1 -and $script:posts[0].Body -ceq $conflictBody -and $script:posts[0].Headers.Count -eq 0) 'A new item did not ask for conflictBehavior=fail.'
        Assert ($script:lookups -eq 0 -and $script:chunks -eq 1) 'An accepted conflictBehavior still looked the name up.'

        $script:posts = @(); $script:rejectBody = $true
        $uploaded = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $file -RemoteItem $null -CreateOnly
        Assert ($uploaded.id -eq 'new' -and $script:posts.Count -eq 2 -and $script:posts[0].Body -ceq $conflictBody) 'A refused body was not retried.'
        Assert ($null -eq $script:posts[1].Body -and $script:posts[1].Headers.Count -eq 0 -and $script:posts[1].Uri -ceq $script:posts[0].Uri -and $script:posts[1].Method -eq 'POST') 'The fallback request differs from the empty-body request.'
        Assert ($script:lookups -eq 1 -and $script:chunks -eq 2 -and $script:cancelled.Count -eq 0) 'The fallback did not look the name up before the last chunk.'
        $script:posts = @()
        $null = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $file -RemoteItem $null -CreateOnly
        Assert ($script:posts.Count -eq 1 -and $null -eq $script:posts[0].Body) 'The fallback was not kept for the rest of the process.'
        Assert (@($script:logs | Where-Object { $_ -like 'WARN*refused conflictBehavior*' }).Count -eq 1) 'The fallback was not logged exactly once.'

        $script:existing = [pscustomobject]@{ id = 'other'; name = 'file.bin'; file = [pscustomobject]@{} }
        $chunksBefore = $script:chunks
        $failure = $null
        try { $null = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $file -RemoteItem $null -CreateOnly } catch { $failure = $_ }
        Assert ($null -ne $failure -and (Get-CloudResponseStatus $failure.Exception) -eq 409) 'An existing name before the last chunk was not reported as a conflict.'
        Assert ($script:chunks -eq $chunksBefore -and $script:cancelled.Count -eq 1) 'The upload session was not cancelled before its last chunk.'

        $script:existing = $null; $script:lookupFails = $true; $failure = $null
        try { $null = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $file -RemoteItem $null -CreateOnly } catch { $failure = $_ }
        Assert ($null -ne $failure -and (Get-CloudResponseStatus $failure.Exception) -eq 503 -and $script:chunks -eq $chunksBefore -and $script:cancelled.Count -eq 2) 'A failed name lookup was treated as absence.'
        $script:lookupFails = $false

        $script:posts = @()
        $null = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $file -RemoteItem ([pscustomobject]@{ id = 'item'; eTag = 'etag-1' }) -ForceUploadSession
        Assert ($script:posts.Count -eq 1 -and $null -eq $script:posts[0].Body -and $script:posts[0].Headers['If-Match'] -eq 'etag-1') 'An update session changed its request.'

        # Through the supervisor's create-only repair: the same outcomes as a name conflict
        # reported by the service, review when the contents differ, adoption when they match.
        function Test-CloudServerPathSupported { return $true }
        $root = Join-Path $scratch 'c1-root'
        New-Item -ItemType Directory -Path (Join-Path $root 'docs') -Force | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $root 'docs\file.bin'), [byte[]](1, 2, 3))
        $script:existing = [pscustomobject]@{ id = 'other'; name = 'file.bin'; eTag = 'o1'; size = 3; file = [pscustomobject]@{} }
        foreach ($same in @($false, $true)) {
            $script:remoteReads = 0; $script:same = $same
            function Get-RemoteItem { $script:remoteReads++; if ($script:remoteReads -eq 1) { return $null }; return $script:existing }
            function Test-RemoteMatchesLocal { return $script:same }
            $result = Invoke-CloudPathRepair -Config @{ SourceRoot = $root; DriveId = 'd' } -RelativePath 'docs\file.bin' -AutoCreateIfRemoteMissing -NoStateSave
            if ($same) { Assert ($result.Adopted -eq 1 -and $result.Failed -eq 0) "Equal content after the cancelled session was not adopted: $($result.Errors -join '; ')" }
            else { Assert ($result.Failed -eq 1 -and (Test-LibraryReviewRequired ([string]$result.Errors[0]))) "Different content after the cancelled session did not go to review: $($result.Errors -join '; ')" }
        }
        $script:CloudSessionConflictBodyRejected = $false
    }
    $scenarios++

    # C6. Retry-After: read from SDK and HttpWebRequest errors, at most 15 minutes.
    & {
        Add-Type -AssemblyName System.Net.Http
        $message = [Net.Http.HttpResponseMessage]::new([Net.HttpStatusCode]::ServiceUnavailable)
        $message.Headers.RetryAfter = [Net.Http.Headers.RetryConditionHeaderValue]::new([TimeSpan]::FromSeconds(42))
        $typed = [InvalidOperationException]::new('typed')
        $typed | Add-Member NoteProperty Response $message
        Assert ((Get-CloudRetryAfterSeconds $typed) -eq 42) 'A typed Retry-After was not read.'
        Assert ((Get-CloudRetryAfterSeconds (New-HttpFailure 429 3600)) -eq 900) 'A Retry-After over 15 minutes was not capped at 900 seconds.'
        $seconds = Get-CloudRetryAfterSeconds (New-HttpFailure 503 ([DateTime]::UtcNow.AddSeconds(120).ToString('r')))
        Assert ($seconds -ge 115 -and $seconds -le 121) "An HTTP-date Retry-After gave $seconds seconds."
        Assert ((Get-CloudRetryAfterSeconds (New-HttpFailure 429)) -eq 0) 'A missing Retry-After was not 0.'
    }
    $scenarios++

    # C6. A long Retry-After is honoured without the old 120-second cap, and a stop request
    # ends the wait. A short one is waited out and the request retried.
    & {
        try {
            $script:CloudThrottleStore = $null
            $script:calls = 0; $script:checks = 0
            function Invoke-MgGraphRequest { $script:calls++; throw (New-HttpFailure 429 300) }
            $script:sleeps = 0
            function Start-Sleep([int]$Milliseconds, [int]$Seconds) {
                $script:sleeps++
                if ($script:sleeps -gt 15) { throw 'The pause went on for 15 s after a stop was requested.' }
                if ($Seconds) { Microsoft.PowerShell.Utility\Start-Sleep -Seconds $Seconds } else { Microsoft.PowerShell.Utility\Start-Sleep -Milliseconds $Milliseconds }
            }
            $started = [DateTime]::UtcNow
            $failure = $null
            try { $null = Invoke-CloudGraph -Method GET -Uri 'https://graph.invalid/a' -ShouldStop { $script:checks++; $script:checks -ge 2 } } catch { $failure = $_ }
            $elapsed = ([DateTime]::UtcNow - $started).TotalSeconds
            $pause = (Get-CloudThrottleStore)['PauseUntilUtc']
            Assert ($null -ne $failure -and (Test-CloudStopRequest $failure.Exception)) "A stop during the pause did not end the request: $failure"
            Assert ($script:calls -eq 1 -and ($pause - $started).TotalSeconds -ge 299) 'A 300-second Retry-After was cut short.'
            Assert ($elapsed -lt 10) "The stop check was not honoured while paused ($elapsed s)."

            $script:CloudThrottleStore = $null
            $script:calls = 0; $script:sleeps = 0
            function Invoke-MgGraphRequest { $script:calls++; if ($script:calls -eq 1) { throw (New-HttpFailure 429 2) }; return 'ok' }
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $answer = Invoke-CloudGraph -Method GET -Uri 'https://graph.invalid/b'
            Assert ($answer -eq 'ok' -and $script:calls -eq 2 -and $watch.Elapsed.TotalSeconds -ge 1.9 -and $watch.Elapsed.TotalSeconds -lt 6) "A 2-second Retry-After was not waited out once ($($watch.Elapsed.TotalSeconds) s)."
        }
        finally { $script:CloudThrottleStore = $null }
    }
    $scenarios++

    # C6. One shared pause: a request in another runspace waits out a Retry-After seen by the
    # first one when both use the store, and does not wait without it.
    & {
        $throttled = @'
param($Store, $Signal)
if ($null -ne $Store) { Set-CloudThrottleStore -Store $Store }
$script:calls = 0
function Invoke-MgGraphRequest {
    $script:calls++
    if ($script:calls -eq 1) {
        $failure = [InvalidOperationException]::new('HTTP 429')
        $failure | Add-Member NoteProperty ResponseStatusCode 429
        $failure | Add-Member NoteProperty Response ([pscustomobject]@{ Headers = @{ 'Retry-After' = '2' } })
        $Signal.ThrottledUtc = [DateTime]::UtcNow
        throw $failure
    }
    return [DateTime]::UtcNow
}
Invoke-CloudGraph -Method GET -Uri 'https://graph.invalid/first'
'@
        $waiting = @'
param($Store, $Signal)
if ($null -ne $Store) { Set-CloudThrottleStore -Store $Store }
function Invoke-MgGraphRequest { return [DateTime]::UtcNow }
while (-not ($Signal.ThrottledUtc -is [DateTime])) { Start-Sleep -Milliseconds 20 }
Start-Sleep -Milliseconds 300
Invoke-CloudGraph -Method GET -Uri 'https://graph.invalid/second'
'@
        foreach ($shared in @($true, $false)) {
            $store = if ($shared) { [hashtable]::Synchronized(@{}) } else { $null }
            $signal = [hashtable]::Synchronized(@{})
            $first = Start-TestRunspace -Script $throttled -Parameters @{ Store = $store; Signal = $signal }
            $second = Start-TestRunspace -Script $waiting -Parameters @{ Store = $store; Signal = $signal }
            $firstRetried = [DateTime](@(Receive-TestRunspace $first)[0])
            $secondCalled = [DateTime](@(Receive-TestRunspace $second)[0])
            $waited = ($secondCalled - [DateTime]$signal.ThrottledUtc).TotalSeconds
            Assert (($firstRetried - [DateTime]$signal.ThrottledUtc).TotalSeconds -ge 1.9) 'The throttled runspace did not wait for its own Retry-After.'
            if ($shared) { Assert ($waited -ge 1.9) "The other runspace did not wait for the shared pause ($waited s)." }
            else { Assert ($waited -lt 1.5) "Without a shared store the other runspace waited ($waited s)." }
        }
    }
    $scenarios++

    # C6. Upload chunks: a 429 waits out its Retry-After and does not use up the three tries
    # for server errors; a real 429 response from HttpWebRequest is read the same way, for
    # chunks and for download URLs.
    & {
        try {
            $script:CloudThrottleStore = $null
            $script:slept = @(); $script:sends = 0
            function Write-CloudLog { }
            function Start-Sleep { param([int]$Seconds, [int]$Milliseconds) if ($Milliseconds) { [Threading.Thread]::Sleep($Milliseconds) } else { $script:slept += @($Seconds) } }
            function Invoke-CloudGraph { return @{ uploadUrl = 'https://upload.invalid/session' } }
            # After a server error the session is asked for its next range; it kept nothing.
            function Get-CloudUploadSessionNextOffset { param($UploadUrl, $What) return [long]0 }
            function Send-CloudChunk {
                $script:sends++
                switch ($script:sends) {
                    1 { throw (New-HttpFailure 429 1) }
                    2 { throw (New-HttpFailure 503) }
                    3 { throw (New-HttpFailure 429 1) }
                    4 { throw (New-HttpFailure 503) }
                    default { return [pscustomobject]@{ id = 'done' } }
                }
            }
            $file = Join-Path $scratch 'c6-upload.bin'
            [IO.File]::WriteAllBytes($file, [byte[]](1, 2, 3, 4, 5))
            $existing = [pscustomobject]@{ id = 'item'; eTag = 'e' }
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $uploaded = try { Send-CloudFile -DriveId d -RelativePath 'docs\big.bin' -LocalPath $file -RemoteItem $existing -ForceUploadSession } catch { [pscustomobject]@{ id = "failed: $($_.Exception.Message)" } }
            Assert ($uploaded.id -eq 'done' -and $script:sends -eq 5) "A throttled chunk was not retried to completion ($($script:sends) sends, upload $($uploaded.id))."
            Assert (($script:slept -join ',') -eq '5,10' -and $watch.Elapsed.TotalSeconds -ge 1.8) "Chunk retries waited '$($script:slept -join ',')' and $($watch.Elapsed.TotalSeconds) s."
        }
        finally { $script:CloudThrottleStore = $null }
    }
    & {
        try {
            $script:CloudThrottleStore = $null
            function Write-CloudLog { }
            $created = '{"id":"up-1","name":"big.bin"}'
            $server = Start-TestHttpServer @(
                "HTTP/1.1 429 Too Many Requests`r`nRetry-After: 1`r`nContent-Length: 0`r`nConnection: close`r`n`r`n",
                "HTTP/1.1 201 Created`r`nContent-Type: application/json`r`nContent-Length: $($created.Length)`r`nConnection: close`r`n`r`n$created")
            try {
                $uploadUrl = "http://127.0.0.1:$($server.Port)/upload"
                function Invoke-CloudGraph { return @{ uploadUrl = $uploadUrl } }
                $file = Join-Path $scratch 'c6-http.bin'
                [IO.File]::WriteAllBytes($file, [byte[]](65, 66, 67, 68, 69))
                $watch = [Diagnostics.Stopwatch]::StartNew()
                $uploaded = Send-CloudFile -DriveId d -RelativePath 'docs\big.bin' -LocalPath $file -RemoteItem ([pscustomobject]@{ id = 'item'; eTag = 'e' }) -ForceUploadSession
                Assert ($uploaded.id -eq 'up-1' -and $watch.Elapsed.TotalSeconds -ge 0.9) 'A real 429 on a chunk was not waited out and retried.'
                Assert ($server.Seen.Count -eq 2 -and $server.Seen[0] -eq 'PUT /upload HTTP/1.1 bytes 0-4/5' -and $server.Seen[1] -eq $server.Seen[0]) "The chunk was not sent again at the same range: $($server.Seen -join ' | ')"
            }
            finally { Stop-TestHttpServer $server }

            $script:CloudThrottleStore = $null
            $server = Start-TestHttpServer @(
                "HTTP/1.1 429 Too Many Requests`r`nRetry-After: 1`r`nContent-Length: 0`r`nConnection: close`r`n`r`n",
                "HTTP/1.1 200 OK`r`nContent-Length: 5`r`nConnection: close`r`n`r`nhello")
            try {
                $downloadUrl = "http://127.0.0.1:$($server.Port)/download"
                function Invoke-CloudGraph { return [pscustomobject]@{ '@microsoft.graph.downloadUrl' = $downloadUrl } }
                $target = Join-Path $scratch 'c6-download.bin'
                Save-CloudRemoteContent -DriveId d -RemoteItem ([pscustomobject]@{ id = 'r' }) -LocalPath $target
                Assert ([IO.File]::ReadAllText($target) -eq 'hello' -and $server.Seen.Count -eq 2) 'A real 429 on a download URL was not retried.'
            }
            finally { Stop-TestHttpServer $server }
        }
        finally { $script:CloudThrottleStore = $null }
    }
    $scenarios++

    # C4. Pull journal: finished or failed pulls leave no entry, also eight at once.
    & {
        $journal = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\pulls'
        function Get-JournalFiles { if (-not [IO.Directory]::Exists($journal)) { return @() } return @([IO.Directory]::GetFiles($journal)) }
        New-Item -ItemType Directory -Path (Join-Path $pullRoot 'docs') -Force | Out-Null
        $worker = @'
param($Root, $Relative)
function Write-CloudLog { }
function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
function Get-RemoteItem { return [pscustomobject]@{ id = 'r'; eTag = 'e'; size = 5; file = [pscustomobject]@{} } }
$remote = [pscustomobject]@{ id = 'r'; eTag = 'e'; size = 5; file = [pscustomobject]@{} }
$null = Invoke-CloudPullFile -Config @{ SourceRoot = $Root; DriveId = 'd' } -RelativePath $Relative -RemoteItem $remote
'done'
'@
        foreach ($number in 1..8) { [IO.File]::WriteAllText((Join-Path $pullRoot "docs\ok-$number.txt"), "old-$number") }
        $jobs = foreach ($number in 1..8) { Start-TestRunspace -Script $worker -Parameters @{ Root = $pullRoot; Relative = "docs\ok-$number.txt" } }
        foreach ($job in $jobs) { Assert (@(Receive-TestRunspace $job)[0] -eq 'done') 'A concurrent pull failed.' }
        foreach ($number in 1..8) { Assert ([IO.File]::ReadAllText((Join-Path $pullRoot "docs\ok-$number.txt")) -eq 'cloud') 'A concurrent pull did not write its file.' }
        Assert (@(Get-JournalFiles).Count -eq 0) 'Finished pulls left journal entries.'

        function Write-CloudLog { }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
        function Get-RemoteItem { return [pscustomobject]@{ id = 'r'; eTag = 'changed'; size = 5; file = [pscustomobject]@{} } }
        [IO.File]::WriteAllText((Join-Path $pullRoot 'docs\failing.txt'), 'old-f')
        $failure = ''
        try { $null = Invoke-CloudPullFile -Config @{ SourceRoot = $pullRoot; DriveId = 'd' } -RelativePath 'docs\failing.txt' -RemoteItem ([pscustomobject]@{ id = 'r'; eTag = 'e'; size = 5; file = [pscustomobject]@{} }) }
        catch { $failure = $_.Exception.Message }
        Assert ($failure -like 'Cloud file changed during download*' -and [IO.File]::ReadAllText((Join-Path $pullRoot 'docs\failing.txt')) -eq 'old-f') 'The failing pull test did not fail as expected.'
        Assert (@(Get-JournalFiles).Count -eq 0 -and @([IO.Directory]::GetFiles((Join-Path $pullRoot 'docs'), '.onedrive-sync-monitor-*')).Count -eq 0) 'A failed pull left a journal entry or a work file.'
    }
    $scenarios++

    # C4. Pulls killed at each step are settled by Repair-CloudInterruptedPulls, which never
    # deletes the previous local file and changes nothing when run again.
    & {
        $journal = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\pulls'
        $docs = Join-Path $pullRoot 'docs'
        $config = @{ SourceRoot = $pullRoot; DriveId = 'd' }
        $dataFolder = Join-Path $scratch 'library-data'
        function Get-JournalEntries { if (-not [IO.Directory]::Exists($journal)) { return @() } return @([IO.Directory]::GetFiles($journal, '*.json')) }
        function Get-WorkFiles { return @([IO.Directory]::GetFiles($docs, '.onedrive-sync-monitor-*')) }
        function Assert-Counts($Counts, [string]$Expected, [string]$Case) {
            $actual = 'Settled={0} PartialsDeleted={1} Restored={2} MovedToRecovery={3} Running={4} Kept={5}' -f $Counts.Settled, $Counts.PartialsDeleted, $Counts.Restored, $Counts.MovedToRecovery, $Counts.Running, $Counts.Kept
            Assert ($actual -eq $Expected) "$Case`: repair returned $actual, expected $Expected."
        }

        # Eight concurrent pulls of one library, killed after the download, before the rename.
        $paths = @(1..8 | ForEach-Object { "docs\concurrent-$_.txt" })
        foreach ($number in 1..8) { [IO.File]::WriteAllText((Join-Path $pullRoot "docs\concurrent-$number.txt"), "old-$number") }
        Invoke-InterruptedPull -Mode BeforeRename -Paths $paths
        $entries = Get-JournalEntries
        Assert ($entries.Count -eq 8) "Concurrent pulls left $($entries.Count) journal entries instead of 8."
        foreach ($entry in $entries) { Assert ([IO.File]::Exists((Read-CloudJsonFile -Path $entry).Partial)) 'A journal entry does not name the download it left.' }
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=8 PartialsDeleted=8 Restored=0 MovedToRecovery=0 Running=0 Kept=0' 'Killed before the rename'
        foreach ($number in 1..8) { Assert ([IO.File]::ReadAllText((Join-Path $pullRoot "docs\concurrent-$number.txt")) -eq "old-$number") 'Repair changed a file whose pull never replaced it.' }
        Assert (@(Get-WorkFiles).Count -eq 0 -and @(Get-JournalEntries).Count -eq 0) 'Repair left work files or journal entries.'
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=0 PartialsDeleted=0 Restored=0 MovedToRecovery=0 Running=0 Kept=0' 'Second repair'

        # Killed between the two renames of File.Replace: the live file is the backup.
        [IO.File]::WriteAllText((Join-Path $pullRoot 'docs\between.txt'), 'old-b')
        Invoke-InterruptedPull -Mode BeforeRename -Paths @('docs\between.txt')
        $entry = Read-CloudJsonFile -Path (@(Get-JournalEntries)[0])
        [IO.File]::Move((Join-Path $pullRoot 'docs\between.txt'), $entry.Backup)
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=1 PartialsDeleted=1 Restored=1 MovedToRecovery=0 Running=0 Kept=0' 'Killed after the backup rename'
        Assert ([IO.File]::Exists((Join-Path $pullRoot 'docs\between.txt')) -and [IO.File]::ReadAllText((Join-Path $pullRoot 'docs\between.txt')) -eq 'old-b') 'The previous local file was not put back.'
        Assert (@(Get-WorkFiles).Count -eq 0 -and @(Get-JournalEntries).Count -eq 0) 'Repair left work files or journal entries after restoring.'

        # Killed after the final rename of a keep-cloud pull, before the backup was moved. While
        # the recovery folder cannot be created, the backup stays where it is.
        [IO.File]::WriteAllText((Join-Path $pullRoot 'docs\after.txt'), 'old-a')
        Invoke-InterruptedPull -Mode AfterReplace -Paths @('docs\after.txt')
        Assert ([IO.File]::ReadAllText((Join-Path $pullRoot 'docs\after.txt')) -eq 'cloud' -and @(Get-WorkFiles).Count -eq 1) 'The pull was not interrupted after its final rename.'
        $recovery = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\recovery'
        $parked = $recovery + '.parked'
        if ([IO.Directory]::Exists($recovery)) { [IO.Directory]::Move($recovery, $parked) }
        [IO.File]::WriteAllText($recovery, 'blocks the recovery folder')
        try { Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=0 PartialsDeleted=0 Restored=0 MovedToRecovery=0 Running=0 Kept=1' 'Recovery folder unavailable' }
        finally { [IO.File]::Delete($recovery); if ([IO.Directory]::Exists($parked)) { [IO.Directory]::Move($parked, $recovery) } }
        Assert (@(Get-WorkFiles).Count -eq 1 -and [IO.File]::ReadAllText(@(Get-WorkFiles)[0]) -eq 'old-a' -and @(Get-JournalEntries).Count -eq 1) 'The previous local file was not kept when it could not be moved.'
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=1 PartialsDeleted=0 Restored=0 MovedToRecovery=1 Running=0 Kept=0' 'Killed after the final rename'
        $kept = @(Get-ChildItem -LiteralPath $recovery -Recurse -File | Where-Object { $_.Name -eq 'after.txt' })
        Assert ($kept.Count -eq 1 -and [IO.File]::ReadAllText($kept[0].FullName) -eq 'old-a') 'The previous local file did not reach the recovery folder.'
        Assert ([IO.File]::ReadAllText((Join-Path $pullRoot 'docs\after.txt')) -eq 'cloud' -and @(Get-WorkFiles).Count -eq 0 -and @(Get-JournalEntries).Count -eq 0) 'Repair after the final rename left the library unsettled.'

        # A8. Killed after the final rename, then the file was deleted (by a user, or by OneDrive
        # applying a cloud deletion) before the repair: the previous copy goes to the recovery
        # folder and the deleted file is not brought back.
        [IO.File]::WriteAllText((Join-Path $pullRoot 'docs\gone-after.txt'), 'old-g')
        Invoke-InterruptedPull -Mode AfterReplace -Paths @('docs\gone-after.txt')
        [IO.File]::Delete((Join-Path $pullRoot 'docs\gone-after.txt'))
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=1 PartialsDeleted=0 Restored=0 MovedToRecovery=1 Running=0 Kept=0' 'Deleted after the final rename'
        Assert (-not [IO.File]::Exists((Join-Path $pullRoot 'docs\gone-after.txt'))) 'A file deleted after its pull finished was brought back (A8).'
        $kept = @(Get-ChildItem -LiteralPath $recovery -Recurse -File | Where-Object { $_.Name -eq 'gone-after.txt' })
        Assert ($kept.Count -eq 1 -and [IO.File]::ReadAllText($kept[0].FullName) -eq 'old-g' -and @(Get-WorkFiles).Count -eq 0 -and @(Get-JournalEntries).Count -eq 0) 'The previous copy of a deleted file did not reach the recovery folder.'

        # A pull of a running process is left alone; an entry naming other files is kept for
        # review; an entry of another library is not this library's to settle.
        $livePartial = Join-Path $docs ('.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.partial')
        [IO.File]::WriteAllText($livePartial, 'downloading')
        $liveEntry = Write-CloudPullJournal -Config $config -RelativePath 'docs\live.txt' -FinalPath (Join-Path $docs 'live.txt') -Partial $livePartial -Backup (Join-Path $docs ('.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.prepull-backup'))
        $precious = Join-Path $docs 'precious.docx'
        [IO.File]::WriteAllText($precious, 'user file')
        $badEntry = Join-Path $journal ([guid]::NewGuid().ToString('N') + '.json')
        Write-CloudJsonFile -Path $badEntry -Value ([pscustomobject]@{ Root = (Get-CloudLocalRoot -Config $config); RelativePath = 'docs\x.txt'; Final = (Join-Path $docs 'x.txt'); Partial = $precious
            Backup = (Join-Path $docs ('.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.prepull-backup')); ProcessId = 0; StartedUtc = [DateTime]::UtcNow.ToString('o') })
        Write-CloudJsonFile -Path (Join-Path $journal ([guid]::NewGuid().ToString('N') + '.json')) -Value ([pscustomobject]@{ Root = 'C:\another library'; RelativePath = 'docs\x.txt'
            Final = 'C:\another library\docs\x.txt'; Partial = $precious; Backup = $precious; ProcessId = 0; StartedUtc = [DateTime]::UtcNow.ToString('o') })
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=0 PartialsDeleted=0 Restored=0 MovedToRecovery=0 Running=1 Kept=1' 'Live, invalid and foreign entries'
        Assert ([IO.File]::Exists($livePartial) -and [IO.File]::Exists($precious) -and @(Get-JournalEntries).Count -eq 3) 'Repair touched a running pull or a file the journal does not own.'

        # A damaged entry is named in the log and left for the next start; the repair goes on.
        $damaged = Join-Path $journal ([guid]::NewGuid().ToString('N') + '.json')
        [IO.File]::WriteAllText($damaged, ([string][char]0) * 64)
        Assert-Counts (Repair-CloudInterruptedPulls -Config $config -DataFolder $dataFolder) 'Settled=0 PartialsDeleted=0 Restored=0 MovedToRecovery=0 Running=1 Kept=1' 'Damaged entry'
        $log = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup.log'
        Assert ([IO.File]::Exists($damaged) -and [IO.File]::ReadAllText($log).Contains("could not read pull journal entry $damaged")) 'A damaged journal entry was skipped without a word.'
    }
    $scenarios++

    # C5. A drain reads to the delta link whatever MaxPages says; without -Drain, MaxPages still
    # bounds the call, as before.
    & {
        . $feedStubs
        $script:feed = New-TestFeed 12
        $state = New-TestDrainState 60
        $result = @{}
        $found = Get-CloudRemoteChangedPaths -Config $feedConfig -State $state -Drain -Result $result
        Assert ($result.Pages -eq 12 -and $result.Complete -and -not $result.Stopped -and $result.Tracked -eq 20 -and $result.Untracked -eq 0 -and $result.Unresolved -eq 0) "Drain result: $(ConvertTo-Json $result -Compress)"
        Assert ($state.RemoteDeltaLink -eq 'https://feed.invalid/delta/after' -and -not $state.RemoteDeltaNextLink) 'The drain did not end at the delta link.'
        Assert ((Test-SameSet $state.PendingPaths (Get-ExpectedChanges 60)) -and (Test-SameSet $found (Get-ExpectedChanges 60))) 'The drain lost or duplicated changed paths.'
        Assert ($script:saves -eq 1) "A drain shorter than the checkpoint interval saved $($script:saves) times."

        $script:served.Clear(); $script:saves = 0
        $state = New-TestDrainState 60
        $found = Get-CloudRemoteChangedPaths -Config $feedConfig -MaxPages 2 -State $state
        Assert ((Test-SameSet $found (Get-ExpectedChanges 10)) -and $state.RemoteDeltaNextLink -eq 'https://feed.invalid/page/3' -and $script:served.Count -eq 2 -and $script:saves -eq 1) 'MaxPages without -Drain changed.'
        $script:served.Clear()
        $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 60)
        Assert ($script:served.Count -eq 10) 'The default page limit changed.'
    }
    $scenarios++

    # C5. ShouldStop ends a drain after the page it follows, with paths and cursor saved together.
    & {
        . $feedStubs
        $script:feed = New-TestFeed 12
        $state = New-TestDrainState 60
        $result = @{}
        $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State $state -Drain -ShouldStop { $script:served.Count -ge 3 } -Result $result
        Assert ($result.Stopped -and -not $result.Complete -and $result.Pages -eq 3 -and $script:served.Count -eq 3) "Stopped drain result: $(ConvertTo-Json $result -Compress)"
        Assert ($state.RemoteDeltaNextLink -eq 'https://feed.invalid/page/4' -and (Test-SameSet $state.PendingPaths (Get-ExpectedChanges 15)) -and $script:saves -eq 1) 'A stopped drain saved an inconsistent checkpoint.'
    }
    $scenarios++

    # C5. Checkpoints on the timer; a run killed after any checkpoint resumes from it without
    # losing or duplicating a path. A failure keeps the pages read before it.
    & {
        . $feedStubs
        $script:feed = New-TestFeed 12
        $script:snapshotFolder = Join-Path $scratch 'c5-checkpoints'
        $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 60) -Drain -CheckpointSeconds 0
        Assert ($script:saves -eq 12) "A zero-second checkpoint interval saved $($script:saves) times for 12 pages."
        $folder = $script:snapshotFolder
        $script:snapshotFolder = ''
        foreach ($page in 1..11) {
            $checkpoint = Read-CloudState -Path (Join-Path $folder ('{0:D3}.json' -f $page))
            Assert ($checkpoint.RemoteDeltaNextLink -eq "https://feed.invalid/page/$($page + 1)" -and (Test-SameSet $checkpoint.PendingPaths (Get-ExpectedChanges (5 * $page)))) "Checkpoint $page does not hold the paths found before its cursor."
            $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State $checkpoint -Drain
            Assert ((Test-SameSet $checkpoint.PendingPaths (Get-ExpectedChanges 60)) -and $checkpoint.RemoteDeltaLink -eq 'https://feed.invalid/delta/after') "Resuming from checkpoint $page lost or duplicated paths."
        }

        $script:feed = New-TestFeed 6
        $script:pageDelayMs = 600; $script:saves = 0
        $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 30) -Drain -CheckpointSeconds 1
        Assert ($script:saves -ge 2 -and $script:saves -le 4) "Six 0.6-second pages with a 1-second checkpoint saved $($script:saves) times."
        $script:pageDelayMs = 0

        $script:feed = New-TestFeed 12
        $script:failOnPage = 3; $script:saves = 0
        $state = New-TestDrainState 60
        $failure = $null
        try { $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State $state -MaxPages 10 } catch { $failure = $_ }
        Assert ($null -ne $failure -and $script:saves -eq 0) 'A failing call without -Drain saved or did not fail.'
        Assert ($state.RemoteDeltaNextLink -eq 'https://feed.invalid/page/3' -and (Test-SameSet $state.PendingPaths (Get-ExpectedChanges 10))) 'After a failure the cursor is ahead of the queued paths.'
        $script:failOnPage = 5; $script:saves = 0
        $state = New-TestDrainState 60
        try { $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State $state -Drain } catch { }
        Assert ($script:saves -eq 1 -and $state.RemoteDeltaNextLink -eq 'https://feed.invalid/page/5' -and (Test-SameSet $state.PendingPaths (Get-ExpectedChanges 20))) 'A failing drain did not keep the pages read before the failure.'
    }
    $scenarios++

    # A3. The caller's BeforeCursorSave runs before every save of the cursor (each checkpoint, the
    # failure save and the final save), so what the caller keeps from the sink is on disk first.
    # When it fails, the cursor is not saved.
    & {
        . $feedStubs
        $script:order = New-Object 'System.Collections.Generic.List[string]'
        function Save-CloudState { param($State, $Path) $script:order.Add('state ' + [string]$State.RemoteDeltaNextLink) }
        $script:feed = New-TestFeed 4
        $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 20) -Drain -CheckpointSeconds 0 -BeforeCursorSave { $script:order.Add('caller') }
        Assert (($script:order -join ',') -eq 'caller,state https://feed.invalid/page/2,caller,state https://feed.invalid/page/3,caller,state https://feed.invalid/page/4,caller,state ') "Drain saves: $($script:order -join ',')"
        $script:order.Clear(); $script:failOnPage = 3
        try { $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 20) -Drain -CheckpointSeconds 0 -BeforeCursorSave { $script:order.Add('caller') } } catch { }
        Assert (($script:order -join ',') -eq 'caller,state https://feed.invalid/page/2,caller,state https://feed.invalid/page/3,caller,state https://feed.invalid/page/3') "Failing drain saves: $($script:order -join ',')"
        $script:order.Clear(); $script:failOnPage = 0
        $failure = $null
        try { $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 20) -Drain -CheckpointSeconds 0 -BeforeCursorSave { throw 'disk full' } } catch { $failure = $_ }
        Assert ($null -ne $failure -and $script:order.Count -eq 0) 'The cursor was saved although the caller could not save what it found.'
        $script:order.Clear()
        $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State (New-TestDrainState 20) -MaxPages 1 -BeforeCursorSave { $script:order.Add('caller') }
        Assert (($script:order -join ',') -eq 'caller,state https://feed.invalid/page/2') "One-page read saves: $($script:order -join ',')"
    }
    $scenarios++

    # C5 and C6. A stop requested while the feed is paused for throttling ends the drain at
    # once, keeping the pages already read.
    & {
        try {
            $script:CloudThrottleStore = $null
            $script:saves = 0; $script:requests = 0
            function Write-CloudLog { }
            function Save-CloudState { $script:saves++ }
            $feed = New-TestFeed 2
            function Invoke-MgGraphRequest {
                param($Method, $Uri)
                $script:requests++
                if ($Uri -like '*/page/2') { throw (New-HttpFailure 429 300) }
                return [pscustomobject]@{ value = $feed[1]; '@odata.nextLink' = 'https://feed.invalid/page/2' }
            }
            $state = New-TestDrainState 10
            $result = @{}
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $null = Get-CloudRemoteChangedPaths -Config $feedConfig -State $state -Drain -ShouldStop { (Get-CloudThrottleStore)['PauseUntilUtc'] -is [DateTime] } -Result $result
            Assert ($result.Stopped -and $result.Pages -eq 1 -and $watch.Elapsed.TotalSeconds -lt 10 -and $script:requests -eq 2) "A stop during a throttle pause: $(ConvertTo-Json $result -Compress) after $($watch.Elapsed.TotalSeconds) s."
            Assert ($state.RemoteDeltaNextLink -eq 'https://feed.invalid/page/2' -and (Test-SameSet $state.PendingPaths (Get-ExpectedChanges 5)) -and $script:saves -eq 1) 'The stopped drain did not save the page it had read.'
        }
        finally { $script:CloudThrottleStore = $null }
    }
    $scenarios++

    # C5. The untracked sink: paths rebuilt from folders in the feed (listed before or after
    # their files), from unchanged tracked files, or from one GET per unknown folder kept for
    # the process; a failed GET counts the file as unresolved and the drain goes on.
    & {
        $script:CloudFolderCaches = $null
        $script:logs = New-Object 'System.Collections.Generic.List[string]'
        $script:gets = New-Object 'System.Collections.Generic.List[string]'
        function Write-CloudLog { param($Message) $script:logs.Add([string]$Message) }
        function Save-CloudState { }
        function New-FeedFile([string]$Id, [string]$Name, [string]$Parent, [string]$ETag = 'x', [long]$Size = 1, [string]$Modified = '2026-12-02T00:00:00Z', [string]$LocalModified = '') {
            $item = [ordered]@{ id = $Id; name = $Name; eTag = $ETag; size = $Size; file = [pscustomobject]@{}; parentReference = [pscustomobject]@{ id = $Parent }; lastModifiedDateTime = $Modified }
            if ($LocalModified) { $item.fileSystemInfo = [pscustomobject]@{ lastModifiedDateTime = $LocalModified } }
            return [pscustomobject]$item
        }
        function New-FeedFolder([string]$Id, [string]$Name, [string]$Parent) { return [pscustomobject]@{ id = $Id; name = $Name; folder = [pscustomobject]@{ childCount = 1 }; parentReference = [pscustomobject]@{ id = $Parent } } }
        function New-FeedDeleted([string]$Id, [string]$Parent = '', [string]$Name = '', [switch]$Folder) {
            $item = [ordered]@{ id = $Id; deleted = [pscustomobject]@{ state = 'deleted' } }
            if ($Parent) { $item.parentReference = [pscustomobject]@{ id = $Parent } }
            if ($Name) { $item.name = $Name }
            if ($Folder) { $item.folder = [pscustomobject]@{} }
            return [pscustomobject]$item
        }
        $sinkPages = @{
            fresh = [pscustomobject]@{ '@odata.nextLink' = 'https://feed.invalid/sink/2'; value = @(
                [pscustomobject]@{ id = 'root'; name = 'root'; root = [pscustomobject]@{}; folder = [pscustomobject]@{} }
                (New-FeedFile 'f-new' 'new.txt' 'fold-B' -Size 10 -LocalModified '2026-12-01T05:00:00Z')
                (New-FeedFolder 'fold-A' 'A' 'root')
                (New-FeedFolder 'fold-B' 'B' 'fold-A')
                (New-FeedFolder 'fold-old' 'Old' 'root')
                (New-FeedFile 'f-new2' 'new2.txt' 'fold-known' -Modified '2026-12-03T01:02:03Z')
                (New-FeedFile 'f-known' 'old.txt' 'fold-known' -ETag 'n1')) }
            'https://feed.invalid/sink/2' = [pscustomobject]@{ '@odata.deltaLink' = 'https://feed.invalid/sink/delta-1'; value = @(
                (New-FeedFile 'f-deep1' 'one.txt' 'fold-deep')
                (New-FeedFile 'f-deep2' 'two.txt' 'fold-deep')
                (New-FeedFile 'f-lost' 'lost.txt' 'fold-fail')
                (New-FeedFile 'f-lost2' 'lost2.txt' 'fold-fail')
                (New-FeedDeleted 'f-gone' 'fold-A' 'gone.txt')
                (New-FeedDeleted 'f-gone2' 'fold-elsewhere')
                (New-FeedDeleted 'fold-gone' -Folder)
                (New-FeedFolder 'fold-same' 'Same' 'root')
                (New-FeedFile 'f-replaced-new' 'replaced.txt' 'fold-same')) }
            'https://feed.invalid/sink/delta-1' = [pscustomobject]@{ '@odata.deltaLink' = 'https://feed.invalid/sink/delta-2'; value = @(
                (New-FeedFile 'f-deep3' 'three.txt' 'fold-deep')) }
            'https://feed.invalid/sink/delta-2' = [pscustomobject]@{ '@odata.deltaLink' = 'https://feed.invalid/sink/delta-3'; value = @(
                (New-FeedFolder 'fold-old' 'New' 'root')
                (New-FeedFile 'f-fresh' 'fresh.txt' 'fold-old')
                (New-FeedFile 'f-keep' 'keep.txt' 'fold-old' -ETag 'k2')
                (New-FeedFile 'f-top' 'tracked.txt' 'fold-top' -ETag 't2')
                (New-FeedFile 'f-deep4' 'four.txt' 'fold-deep')
                (New-FeedFile 'f-bad' 'bad|name.txt' 'fold-A')) }
            'https://feed.invalid/sink/delta-3' = [pscustomobject]@{ '@odata.deltaLink' = 'https://feed.invalid/sink/delta-4'; value = @(
                (New-FeedFile 'f-plain' 'plain.txt' 'fold-unseen')) }
        }
        function Invoke-CloudGraph {
            param($Method, $Uri, $ShouldStop)
            if ($Uri -match '/items/([^?]+)\?') {
                $id = $Matches[1]
                $script:gets.Add($id)
                if ($id -eq 'fold-deep') { return [pscustomobject]@{ id = 'fold-deep'; name = 'Deep'; parentReference = [pscustomobject]@{ id = 'fold-top'; path = '/drives/d/root:/Top' } } }
                if ($id -eq 'fold-top') { return [pscustomobject]@{ id = 'fold-top'; name = 'Top'; parentReference = [pscustomobject]@{ id = 'root'; path = '/drives/d/root:' } } }
                throw (New-HttpFailure 503)
            }
            $key = if ($Uri -like '*/root/delta?*') { 'fresh' } else { $Uri }
            return $sinkPages[$key]
        }
        $state = Read-CloudState -Path (Join-Path $scratch 'absent-sink.json')
        $state.Files['Old\keep.txt'] = @{ RemoteId = 'f-keep'; ETag = 'k1' }
        $state.Files['Known\old.txt'] = @{ RemoteId = 'f-known'; ETag = 'n1' }
        $state.Files['Top\tracked.txt'] = @{ RemoteId = 'f-top'; ETag = 't1' }
        $state.Files['Same\replaced.txt'] = @{ RemoteId = 'f-replaced-old'; ETag = 'r1' }
        $config = @{ DriveId = 'sink-drive'; SourceRoot = 'C:\library' }
        function Format-Sink($Sink) { return (@($Sink | ForEach-Object { '{0}|{1}|{2}' -f $_.Path, $_.RemoteId, $_.Deleted }) -join '; ') }

        $sink = New-Object 'System.Collections.Generic.List[object]'
        $result = @{}
        $found = Get-CloudRemoteChangedPaths -Config $config -State $state -Drain -UntrackedSink $sink -Result $result
        Assert ((Format-Sink $sink) -eq 'A\B\new.txt|f-new|False; Known\new2.txt|f-new2|False; Top\Deep\one.txt|f-deep1|False; Top\Deep\two.txt|f-deep2|False; A\gone.txt|f-gone|True; |f-gone2|True') "First pass sink: $(Format-Sink $sink)"
        Assert ($sink[0].Size -is [long] -and $sink[0].Size -eq 10 -and $sink[0].LastModifiedUtc -is [DateTime] -and $sink[0].LastModifiedUtc.Kind -eq 'Utc' -and $sink[0].LastModifiedUtc -eq [DateTime]::new(2026, 12, 1, 5, 0, 0)) 'The sink entry did not take the file system modified time.'
        Assert ($sink[1].LastModifiedUtc -eq [DateTime]::new(2026, 12, 3, 1, 2, 3)) 'Without fileSystemInfo the sink entry did not take lastModifiedDateTime.'
        Assert ($result.Pages -eq 2 -and $result.Complete -and $result.Tracked -eq 1 -and $result.Untracked -eq 6 -and $result.Unresolved -eq 2 -and -not $result.Stopped) "First pass result: $(ConvertTo-Json $result -Compress)"
        Assert ((@($found) -join ',') -eq 'Same\replaced.txt' -and ($script:gets -join ',') -eq 'fold-deep,fold-fail') "First pass queued '$(@($found) -join ',')' and read folders '$($script:gets -join ',')'."
        Assert (@($script:logs | Where-Object { $_ -like 'WARN could not read cloud folder fold-fail*' }).Count -eq 1) 'The failed folder read was not logged once.'

        $sink.Clear()
        $null = Get-CloudRemoteChangedPaths -Config $config -State $state -Drain -UntrackedSink $sink -Result $result
        Assert ((Format-Sink $sink) -eq 'Top\Deep\three.txt|f-deep3|False' -and $script:gets.Count -eq 2) "A folder read in an earlier call was read again: $(Format-Sink $sink); $($script:gets -join ',')"

        $sink.Clear()
        $found = Get-CloudRemoteChangedPaths -Config $config -State $state -Drain -UntrackedSink $sink -Result $result
        Assert ((Format-Sink $sink) -eq 'New\fresh.txt|f-fresh|False; New\keep.txt|f-keep|False; Top\Deep\four.txt|f-deep4|False') "After a folder rename: $(Format-Sink $sink)"
        Assert ((@($found) -join ',') -eq 'Old\keep.txt,Top\tracked.txt' -and $result.Unresolved -eq 1 -and ($script:gets -join ',') -eq 'fold-deep,fold-fail,fold-top') "After a folder rename: queued '$(@($found) -join ',')', unresolved $($result.Unresolved), reads '$($script:gets -join ',')'."
        Assert (Test-SameSet $state.PendingPaths @('Same\replaced.txt', 'Old\keep.txt', 'Top\tracked.txt')) 'Tracked changes were not queued once each.'

        $found = Get-CloudRemoteChangedPaths -Config $config -State $state -MaxPages 1
        Assert (@($found).Count -eq 0 -and $script:gets.Count -eq 3) 'Without a sink the change feed read a folder.'
    }
    $scenarios++
}
finally {
    $env:LOCALAPPDATA = $savedLocalAppData
    Remove-Item -LiteralPath ('\\?\' + $scratch) -Recurse -Force -ErrorAction SilentlyContinue
}
"PASS: $scenarios cloud engine scenarios (no live data changed)."
