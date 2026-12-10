param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
# Audit round 2, the engine's local-file half: pulls, replaces, local scans and the temporary
# files of state saves, under the conditions of the file server. Every write goes to a temporary
# folder; LOCALAPPDATA (log, recovery folder, pull journal) is redirected before the engine is
# loaded. Graph and the download are stubs; nothing here contacts a network host.
$scratch = Join-Path $env:TEMP ('OdsmAudit2Local-' + [guid]::NewGuid().ToString('N'))
$savedLocalAppData = $env:LOCALAPPDATA
$env:LOCALAPPDATA = Join-Path $scratch 'appdata'
New-Item -ItemType Directory -Path $env:LOCALAPPDATA -Force | Out-Null
# Dot-sourcing the engine resets $SourceRoot (a parameter of the engine script).
$engineRoot = $SourceRoot
. (Join-Path $engineRoot 'OneDriveCloudBackup.ps1') -LoadFunctionsOnly
$ErrorActionPreference = 'Stop'
$script:realHash = ${function:Get-CloudFileHash}
$script:realContentPresent = ${function:Test-LocalContentPresent}
$script:cases = 0
$script:failures = 0

function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Clear-PullJournal {
    $folder = Get-CloudPullJournalFolder
    if ([IO.Directory]::Exists($folder)) { foreach ($file in [IO.Directory]::GetFiles($folder)) { [IO.File]::Delete($file) } }
}
function Invoke-Case([string]$Name, [scriptblock]$Body) {
    $script:cases++
    try { & $Body; "PASS $Name" }
    catch { $script:failures++; "FAIL $Name :: $($_.Exception.Message)" }
    finally { Clear-PullJournal }
}
function Get-JournalEntries {
    $folder = Get-CloudPullJournalFolder
    if (-not [IO.Directory]::Exists($folder)) { return @() }
    return @([IO.Directory]::GetFiles($folder, '*.json'))
}
function Get-WorkFiles([string]$Folder) { return @([IO.Directory]::GetFiles($Folder, '.onedrive-sync-monitor-*')) }
function New-Library([string]$Name) {
    $root = Join-Path $scratch $Name
    [void][IO.Directory]::CreateDirectory((Join-Path $root 'docs'))
    return [pscustomobject]@{ DriveId = 'd'; SourceRoot = $root }
}
function New-Remote([long]$Size = 5, $Modified = $null) {
    $remote = [pscustomobject]@{ id = 'r'; eTag = 'e'; size = $Size; file = [pscustomobject]@{} }
    if ($null -ne $Modified) { $remote | Add-Member NoteProperty fileSystemInfo ([pscustomobject]@{ lastModifiedDateTime = $Modified }) }
    return $remote
}
function Set-EntryOwnerGone([string]$EntryPath) {
    # The process that wrote the entry has exited, as after a kill or a restart.
    $entry = Read-CloudJsonFile -Path $EntryPath
    $entry.ProcessId = 0
    Write-CloudJsonFile -Value $entry -Path $EntryPath -Depth 2
}
function New-JournalEntry($Config, [string]$Name, [string]$Suffix) {
    $docs = Join-Path $Config.SourceRoot 'docs'
    $paths = [pscustomobject]@{ Final = (Join-Path $docs $Name)
        Partial = (Join-Path $docs ('.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.' + $Suffix))
        Backup = (Join-Path $docs ('.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.prepull-backup')) }
    $entry = Write-CloudPullJournal -Config $Config -RelativePath ('docs\' + $Name) -FinalPath $paths.Final -Partial $paths.Partial -Backup $paths.Backup
    Set-EntryOwnerGone $entry
    return $paths
}

try {
    # FS-1. File.Replace can fail after it renamed the user's file to the backup name (Win32
    # error 1177). Test-LocalContentPresent runs again just before File.Replace; its second call
    # here does that rename, so the real File.Replace fails and leaves the files that error leaves.
    Invoke-Case 'FS-1 a replace that fails after renaming the user file puts the file back' {
        $config = New-Library 'fs1-back'
        $docs = Join-Path $config.SourceRoot 'docs'
        $script:fs1Local = Join-Path $docs 'Bridge.dwg'
        [IO.File]::WriteAllText($script:fs1Local, 'engineer drawing')
        function Write-CloudLog { }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $script:contentChecks = 0
        function Test-LocalContentPresent { param($Item)
            $present = & $script:realContentPresent -Item $Item
            $script:contentChecks++
            if ($script:contentChecks -eq 2) { [IO.File]::Move($script:fs1Local, (Read-CloudJsonFile -Path @(Get-JournalEntries)[0]).Backup) }
            return $present
        }
        $failure = ''
        try { $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\Bridge.dwg' -RemoteItem (New-Remote) -ExpectedSignature (Get-CloudLocalSignature (Get-Item -LiteralPath $script:fs1Local)) }
        catch { $failure = $_.Exception.Message }
        Assert ($script:contentChecks -eq 2) "The replace seam ran $($script:contentChecks) times instead of 2."
        Assert ($failure -like '*Replace*') "The pull did not report the failed replace: '$failure'."
        Assert ([IO.File]::Exists($script:fs1Local) -and [IO.File]::ReadAllText($script:fs1Local) -eq 'engineer drawing') 'The user file is not at its path after the failed replace.'
        Assert ((Get-WorkFiles $docs).Count -eq 0 -and (Get-JournalEntries).Count -eq 0) 'The failed pull left work files or a journal entry.'
    }

    Invoke-Case 'FS-1 a user file that cannot be put back at once is restored by the next start' {
        $config = New-Library 'fs1-later'
        $docs = Join-Path $config.SourceRoot 'docs'
        $script:fs1Local = Join-Path $docs 'Pier.dwg'
        [IO.File]::WriteAllText($script:fs1Local, 'engineer pier')
        function Write-CloudLog { }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $script:contentChecks = 0; $script:fs1Lock = $null
        function Test-LocalContentPresent { param($Item)
            $present = & $script:realContentPresent -Item $Item
            $script:contentChecks++
            if ($script:contentChecks -eq 2) {
                $backup = (Read-CloudJsonFile -Path @(Get-JournalEntries)[0]).Backup
                [IO.File]::Move($script:fs1Local, $backup)
                # Held open without delete sharing (an antivirus scan): it cannot be renamed yet.
                $script:fs1Lock = [IO.File]::Open($backup, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
            }
            return $present
        }
        try { $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\Pier.dwg' -RemoteItem (New-Remote) -ExpectedSignature (Get-CloudLocalSignature (Get-Item -LiteralPath $script:fs1Local)) }
        catch { }
        finally { if ($script:fs1Lock) { $script:fs1Lock.Dispose() } }
        $entries = @(Get-JournalEntries)
        Assert ($entries.Count -eq 1) "The failed pull left $($entries.Count) journal entries instead of 1."
        $entry = Read-CloudJsonFile -Path $entries[0]
        Assert ([IO.File]::Exists($entry.Partial) -and [IO.File]::Exists($entry.Backup)) 'The work files the next start needs to restore the user file were not kept.'
        Set-EntryOwnerGone $entries[0]
        $counts = Repair-CloudInterruptedPulls -Config $config
        Assert ($counts.Restored -eq 1 -and $counts.Settled -eq 1 -and $counts.MovedToRecovery -eq 0) "The next start did not restore the file: Restored=$($counts.Restored) MovedToRecovery=$($counts.MovedToRecovery)."
        Assert ([IO.File]::Exists($script:fs1Local) -and [IO.File]::ReadAllText($script:fs1Local) -eq 'engineer pier') 'The user file is not at its path after the repair.'
        Assert ((Get-WorkFiles $docs).Count -eq 0 -and (Get-JournalEntries).Count -eq 0) 'The repair left work files or a journal entry.'
    }

    # Contract 1. The download work file ends in .partial.tmp (OneDrive never syncs .tmp); the
    # journal repair accepts both suffixes, so a journal written by 1.8.0 still settles.
    Invoke-Case 'Contract 1 the download work file is named .partial.tmp' {
        $config = New-Library 'c1-name'
        [IO.File]::WriteAllText((Join-Path $config.SourceRoot 'docs\a.txt'), 'old')
        $script:downloadPaths = New-Object 'System.Collections.Generic.List[string]'
        $script:journalPartials = New-Object 'System.Collections.Generic.List[string]'
        function Write-CloudLog { }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath)
            $script:downloadPaths.Add($LocalPath)
            $script:journalPartials.Add([string](Read-CloudJsonFile -Path @(Get-JournalEntries)[0]).Partial)
            [IO.File]::WriteAllText($LocalPath, 'cloud')
        }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\a.txt' -RemoteItem (New-Remote)
        $name = [IO.Path]::GetFileName($script:downloadPaths[0])
        Assert ($name -cmatch '^\.onedrive-sync-monitor-[0-9a-f]{32}\.partial\.tmp$') "The download work file is named $name."
        Assert ($script:journalPartials[0] -eq $script:downloadPaths[0]) 'The journal does not name the download work file.'
        Assert ([IO.File]::ReadAllText((Join-Path $config.SourceRoot 'docs\a.txt')) -eq 'cloud') 'The pull did not write the file.'
    }

    Invoke-Case 'Contract 1 repair settles .partial (1.8.0) and .partial.tmp journals; A8 holds for both' {
        $config = New-Library 'c1-repair'
        $docs = Join-Path $config.SourceRoot 'docs'
        function Write-CloudLog { }
        foreach ($suffix in 'partial', 'partial.tmp') {
            $tag = $suffix.Replace('.', '-')
            # Killed between the two renames of File.Replace: the user file goes back under its name.
            $between = New-JournalEntry $config "between-$tag.dwg" $suffix
            [IO.File]::WriteAllText($between.Backup, 'user between'); [IO.File]::WriteAllText($between.Partial, 'cloud')
            # A8: the pull finished and the file was deleted since: not brought back, kept in recovery.
            $gone = New-JournalEntry $config "gone-$tag.dwg" $suffix
            [IO.File]::WriteAllText($gone.Backup, 'user gone')
            # Killed before the rename: the download is deleted and the user file is left alone.
            $before = New-JournalEntry $config "before-$tag.dwg" $suffix
            [IO.File]::WriteAllText($before.Final, 'user before'); [IO.File]::WriteAllText($before.Partial, 'cloud')
            $counts = Repair-CloudInterruptedPulls -Config $config
            $actual = 'Settled={0} PartialsDeleted={1} Restored={2} MovedToRecovery={3} Kept={4}' -f $counts.Settled, $counts.PartialsDeleted, $counts.Restored, $counts.MovedToRecovery, $counts.Kept
            Assert ($actual -eq 'Settled=3 PartialsDeleted=2 Restored=1 MovedToRecovery=1 Kept=0') ".$suffix journal: repair returned $actual."
            Assert ([IO.File]::ReadAllText($between.Final) -eq 'user between') ".$suffix journal: the user file was not put back."
            Assert (-not [IO.File]::Exists($gone.Final)) ".$suffix journal: a file deleted after its pull was brought back (A8)."
            Assert ([IO.File]::ReadAllText($before.Final) -eq 'user before') ".$suffix journal: the user file was changed."
            Assert ((Get-WorkFiles $docs).Count -eq 0 -and (Get-JournalEntries).Count -eq 0) ".$suffix journal: repair left work files or entries."
        }
        $kept = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\recovery') -Recurse -File | Where-Object { $_.Name -like 'gone-*' })
        Assert ($kept.Count -eq 2) "The recovery folder holds $($kept.Count) copies of deleted files instead of 2."
        # A name that only resembles a work file is not trusted.
        $odd = New-JournalEntry $config 'odd.dwg' 'partial.tmp.bak'
        [IO.File]::WriteAllText($odd.Partial, 'not ours'); [IO.File]::WriteAllText($odd.Backup, 'user odd')
        $counts = Repair-CloudInterruptedPulls -Config $config
        Assert ($counts.Kept -eq 1 -and [IO.File]::Exists($odd.Partial) -and [IO.File]::Exists($odd.Backup)) 'A journal entry naming a foreign file was acted on.'
    }

    # G8. A pulled file keeps the cloud file's modified date, not the download time.
    Invoke-Case 'G8 a pulled file keeps the cloud modified date; a date that cannot be set never fails it' {
        $config = New-Library 'g8'
        $local = Join-Path $config.SourceRoot 'docs\drawing.dwg'
        [IO.File]::WriteAllText($local, 'old')
        [IO.File]::SetLastWriteTimeUtc($local, [DateTime]::new(2026, 12, 1, 8, 0, 0, [DateTimeKind]::Utc))
        $script:logs = New-Object 'System.Collections.Generic.List[string]'
        function Write-CloudLog { param($Message) $script:logs.Add([string]$Message) }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $expected = [DateTime]::new(2026, 12, 9, 22, 15, 30, [DateTimeKind]::Utc)
        $pulled = Invoke-CloudPullFile -Config $config -RelativePath 'docs\drawing.dwg' -RemoteItem (New-Remote 5 '2026-12-09T22:15:30Z') -ExpectedSignature (Get-CloudLocalSignature (Get-Item -LiteralPath $local))
        Assert ($pulled.LastWriteTimeUtc -eq $expected -and [IO.File]::GetLastWriteTimeUtc($local) -eq $expected) "A replaced file has modified date $($pulled.LastWriteTimeUtc.ToString('o')), not the cloud date."
        # A new file, with the date as a DateTime (the Graph SDK may give one).
        $created = [DateTime]::new(2025, 3, 1, 2, 0, 0, [DateTimeKind]::Utc)
        $new = Invoke-CloudPullFile -Config $config -RelativePath 'docs\new.dwg' -RemoteItem (New-Remote 5 $created)
        Assert ($new.LastWriteTimeUtc -eq $created) "A new file has modified date $($new.LastWriteTimeUtc.ToString('o')), not the cloud date."
        # A date Windows cannot store is logged; the pull still succeeds.
        $odd = Invoke-CloudPullFile -Config $config -RelativePath 'docs\odd.dwg' -RemoteItem (New-Remote 5 '1600-01-01T00:00:00Z')
        Assert ([IO.File]::ReadAllText($odd.FullName) -eq 'cloud') 'The pull with an odd cloud date did not write the file.'
        Assert (@($script:logs | Where-Object { $_ -like 'WARN*modified date*' }).Count -eq 1) 'The date that could not be set was not logged.'
    }

    # FS-4. Free space on the target volume is checked before the download (cloud size + 1 GiB).
    Invoke-Case 'FS-4 a pull larger than free space plus 1 GiB is refused before the download' {
        $config = New-Library 'fs4'
        $docs = Join-Path $config.SourceRoot 'docs'
        $local = Join-Path $docs 'site-scan.rcp'
        [IO.File]::WriteAllText($local, 'old')
        $script:downloads = 0
        function Write-CloudLog { }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) $script:downloads++; throw 'stub: download not performed' }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $free = (New-Object IO.DriveInfo ([IO.Path]::GetPathRoot($config.SourceRoot))).AvailableFreeSpace
        foreach ($size in @(($free + 10GB), ($free - 512MB))) {
            $failure = ''
            try { $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\site-scan.rcp' -RemoteItem (New-Remote $size) -ExpectedSignature (Get-CloudLocalSignature (Get-Item -LiteralPath $local)) }
            catch { $failure = $_.Exception.Message }
            Assert ($failure -like '*Not enough free disk space to download the cloud file*') "A $size-byte pull with $free bytes free was not refused: '$failure'."
        }
        Assert ($script:downloads -eq 0) 'A download started without the free space for it.'
        Assert ([IO.File]::ReadAllText($local) -eq 'old' -and (Get-WorkFiles $docs).Count -eq 0 -and (Get-JournalEntries).Count -eq 0) 'A refused pull changed the file or left work files.'
        # A folder whose path is over 259 characters is measured too.
        $deep = 'docs\' + ('d' * 120) + '\' + ('e' * 120) + '\scan.rcp'
        Assert (($config.SourceRoot + '\' + $deep).Length -gt 259) 'The deep test path is not over 259 characters.'
        $failure = ''
        try { $null = Invoke-CloudPullFile -Config $config -RelativePath $deep -RemoteItem (New-Remote ($free + 10GB)) } catch { $failure = $_.Exception.Message }
        Assert ($failure -like '*Not enough free disk space to download the cloud file*' -and $script:downloads -eq 0) "A pull into a long path was not checked: '$failure'."
        # Free space that cannot be measured does not block the pull.
        function Get-CloudFreeDiskSpace { param($Folder) return -1 }
        try { $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\site-scan.rcp' -RemoteItem (New-Remote ($free + 10GB)) -ExpectedSignature (Get-CloudLocalSignature (Get-Item -LiteralPath $local)) } catch { }
        Assert ($script:downloads -eq 1) 'A pull whose free space could not be measured was refused.'
    }

    # FS-6. A read-only local file is refused before the download, not downloaded every cycle.
    Invoke-Case 'FS-6 a read-only local file is refused before the download' {
        $config = New-Library 'fs6'
        $docs = Join-Path $config.SourceRoot 'docs'
        $local = Join-Path $docs 'GA-101 rev C.pdf'
        [IO.File]::WriteAllText($local, 'revision C')
        [IO.File]::SetAttributes($local, [IO.FileAttributes]::ReadOnly)
        try {
            $script:downloads = 0
            function Write-CloudLog { }
            function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) $script:downloads++; [IO.File]::WriteAllText($LocalPath, 'cloud') }
            function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
            $failure = ''
            try { $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\GA-101 rev C.pdf' -RemoteItem (New-Remote) -ExpectedSignature (Get-CloudLocalSignature (Get-Item -LiteralPath $local)) }
            catch { $failure = $_.Exception.Message }
            Assert ($failure -like '*Local file is read-only*') "The read-only file was not refused: '$failure'."
            Assert ($script:downloads -eq 0) 'The cloud file was downloaded for a read-only local file.'
            Assert ([IO.File]::ReadAllText($local) -eq 'revision C' -and ([IO.File]::GetAttributes($local) -band [IO.FileAttributes]::ReadOnly)) 'The read-only file was changed.'
            Assert ((Get-WorkFiles $docs).Count -eq 0 -and (Get-JournalEntries).Count -eq 0) 'The refused pull left work files or a journal entry.'
        }
        finally { [IO.File]::SetAttributes($local, [IO.FileAttributes]::Normal) }
    }

    # FS-5. One folder that cannot be read does not stop the scan, and its files never look deleted.
    Invoke-Case 'FS-5 an unreadable folder is logged once and skipped; its files never look deleted' {
        $root = Join-Path $scratch 'acl\Docs'
        foreach ($folder in 'A', 'B Locked', 'C') { [void][IO.Directory]::CreateDirectory((Join-Path $root $folder)) }
        foreach ($file in 'A\1.dwg', 'B Locked\2.dwg', 'C\3.dwg') { [IO.File]::WriteAllText((Join-Path $root $file), $file) }
        $locked = Join-Path $root 'B Locked'
        $me = '*' + [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $null = & icacls.exe $locked /deny "${me}:(OI)(CI)(RD,RA)" /Q
        Assert ($LASTEXITCODE -eq 0) 'icacls could not deny the test folder.'
        try {
            $script:logs = New-Object 'System.Collections.Generic.List[string]'
            function Write-CloudLog { param($Message) $script:logs.Add([string]$Message) }
            $found = @(Get-LocalFiles -Root $root | ForEach-Object { $_.Name } | Sort-Object)
            Assert (($found -join ',') -eq '1.dwg,3.dwg') "The scan returned [$($found -join ',')]."
            $null = @(Get-LocalFiles -Root $root)
            $config = [pscustomobject]@{ SourceRoot = $root; DriveId = 'd' }
            $files = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($relative in 'A\1.dwg', 'B Locked\2.dwg', 'C\gone.dwg') { $files[$relative] = @{ Signature = 'x'; ETag = 'e' } }
            $paths = @(Get-CloudReconciliationPaths -Config $config -State @{ Files = $files } -KnownOnly)
            Assert ($paths -notcontains 'B Locked\2.dwg') 'A file in the unreadable folder was taken for deleted.'
            Assert ($paths -contains 'C\gone.dwg') 'A deleted file in a readable folder was not reported.'
            $warned = @($script:logs | Where-Object { $_ -like 'WARN*B Locked*' })
            Assert ($warned.Count -eq 1) "The unreadable folder was logged $($warned.Count) times over three scans."
            # The library root itself still fails: a library that cannot be read never looks empty.
            $failure = ''
            try { $null = @(Get-LocalFiles -Root (Join-Path $scratch 'acl\Missing')) } catch { $failure = $_.Exception.Message }
            Assert ($failure) 'A missing library root looked like an empty library.'
        }
        finally { $null = & icacls.exe $locked /remove:d $me /Q }
    }

    # FS-10. Win32 drops a trailing space or dot from a name; such paths must use the \\?\ form.
    Invoke-Case 'FS-10 names ending in a space or a dot reach the right file' {
        $config = New-Library 'names'
        $root = $config.SourceRoot
        $files = [ordered]@{ 'N\plan.dwg' = 'plain'; 'N\plan.dwg ' = 'space'; 'N\plan.dwg.' = 'dot'; 'Rev A.\x.dwg' = 'dotted folder'; 'Sub \y.dwg' = 'spaced folder' }
        foreach ($relative in $files.Keys) {
            $full = '\\?\' + $root + '\' + $relative
            [void][IO.Directory]::CreateDirectory($full.Substring(0, $full.LastIndexOf('\')))
            [IO.File]::WriteAllText($full, $files[$relative])
        }
        foreach ($relative in $files.Keys) {
            $item = Get-CloudLocalFileItemIfPresent -LiteralPath (Resolve-CloudLocalFilePath -Config $config -RelativePath $relative)
            $content = if ($null -eq $item) { '(not found)' } else { [IO.File]::ReadAllText($item.FullName) }
            Assert ($content -eq $files[$relative]) "Resolving '$relative' reached '$content'."
        }
        $seen = @{}
        foreach ($item in @(Get-LocalFiles -Root $root)) { $seen[(Get-CloudLocalRelativePath -Config $config -FullPath $item.FullName)] = [IO.File]::ReadAllText($item.FullName) }
        foreach ($relative in $files.Keys) { Assert ($seen[$relative] -eq $files[$relative]) "The scan read '$($seen[$relative])' for '$relative'." }
        $target = Resolve-CloudLocalFilePath -Config $config -RelativePath 'New .\Deep \f.dwg'
        Confirm-CloudLocalParentPath -Config $config -FullPath $target -Create
        Assert ([IO.Directory]::Exists('\\?\' + $root + '\New .\Deep ') -and -not [IO.Directory]::Exists('\\?\' + $root + '\New')) 'Folders ending in a space or a dot were created under other names.'
        function Write-CloudLog { }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud') }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $spaced = Get-CloudLocalFileItemIfPresent -LiteralPath (Resolve-CloudLocalFilePath -Config $config -RelativePath 'N\plan.dwg ')
        $null = Invoke-CloudPullFile -Config $config -RelativePath 'N\plan.dwg ' -RemoteItem (New-Remote) -ExpectedSignature (Get-CloudLocalSignature $spaced)
        Assert ([IO.File]::ReadAllText('\\?\' + $root + '\N\plan.dwg ') -eq 'cloud' -and [IO.File]::ReadAllText('\\?\' + $root + '\N\plan.dwg') -eq 'plain') 'A pull of a name ending in a space wrote another file.'
    }

    Invoke-Case 'FS-10 a name with a broken character is refused before Graph or a state write' {
        $config = New-Library 'broken'
        $root = $config.SourceRoot
        $bad = 'docs\x' + [char]0xD800 + 'y.dwg'
        $pair = 'docs\smile' + [char]0xD83D + [char]0xDE00 + '.dwg'
        foreach ($relative in $bad, $pair, 'docs\fine.dwg') { [IO.File]::WriteAllText('\\?\' + $root + '\' + $relative, 'x') }
        $script:remoteAsked = New-Object 'System.Collections.Generic.List[string]'
        function Write-CloudLog { }
        function Get-RemoteItem { param($DriveId, $RelativePath) $script:remoteAsked.Add($RelativePath); return $null }
        $result = Invoke-CloudPathRepair -Config $config -RelativePath $bad -NoStateSave -DeferMissingRemote
        Assert ($result.Failed -eq 1 -and ([string]@($result.Errors)[0]) -like '*Local name has a character OneDrive cannot store*') "The worker returned: $(@($result.Errors) -join '; ')"
        Assert ($script:remoteAsked.Count -eq 0) 'Graph was asked for a name with a broken character.'
        $valid = Invoke-CloudPathRepair -Config $config -RelativePath $pair -NoStateSave -DeferMissingRemote
        Assert ($valid.Failed -eq 0 -and $script:remoteAsked -contains $pair) 'A name with a valid surrogate pair was refused.'
        # The single-library scan.
        $StatePath = Join-Path $scratch 'broken-state.json'
        $script:remoteAsked.Clear()
        $scan = Invoke-CloudScan -Config $config
        Assert (@(@($scan.Errors) | Where-Object { $_ -like '*Local name has a character OneDrive cannot store*' }).Count -eq 1) "The scan returned: $(@($scan.Errors) -join '; ')"
        Assert ($script:remoteAsked -notcontains $bad -and $script:remoteAsked -contains 'docs\fine.dwg') 'The scan asked Graph for a name with a broken character.'
        Assert (@((Read-CloudState -Path $StatePath).Files.Keys | Where-Object { $_ -like 'docs\x*y.dwg' }).Count -eq 0) 'A name with a broken character was written to the state.'
    }

    # P2. Worker runspaces run with ErrorActionPreference Continue: a missing path must still be an
    # error at the Get-Item that meets it, and a missing library root is never recreated.
    Invoke-Case 'P2 a missing library root is an error and is never recreated' {
        $base = Join-Path $scratch 'p2'
        [void][IO.Directory]::CreateDirectory($base)
        $root = Join-Path $base 'LibraryRootThatIsGone'
        $config = [pscustomobject]@{ SourceRoot = $root }
        $script:p2Failure = ''
        & {
            $ErrorActionPreference = 'Continue'
            try { Confirm-CloudLocalParentPath -Config $config -FullPath ($root + '\Rev A\Drawings\plan.dwg') -Create }
            catch { $script:p2Failure = $_.Exception.Message }
        } 2>$null
        Assert ($script:p2Failure) 'A missing library root did not fail.'
        Assert (-not [IO.Directory]::Exists($root)) 'The missing library root was recreated.'
        [void][IO.Directory]::CreateDirectory($root)
        & { $ErrorActionPreference = 'Continue'; Confirm-CloudLocalParentPath -Config $config -FullPath ($root + '\Rev A\Drawings\plan.dwg') -Create }
        Assert ([IO.Directory]::Exists($root + '\Rev A\Drawings')) 'Missing folders below an existing root were not created.'
    }

    Invoke-Case 'P2 a file gone right after its upload is an error, not a pushed file' {
        $config = New-Library 'p2-push'
        $local = Join-Path $config.SourceRoot 'docs\a.txt'
        [IO.File]::WriteAllText($local, 'v1')
        $known = New-CloudFileStateEntry -Signature 'old' -RemoteItem ([pscustomobject]@{ id = 'r'; eTag = 'e1' }) -ContentHash (& $script:realHash -LiteralPath $local).Hash
        [IO.File]::WriteAllText($local, 'v2')
        $remote = [pscustomobject]@{ id = 'r'; eTag = 'e1'; size = 2; file = [pscustomobject]@{} }
        function Write-CloudLog { }
        function Send-CloudFile { return [pscustomobject]@{ id = 'r'; eTag = 'e2' } }
        $script:hashCalls = 0
        function Get-CloudFileHash { param($LiteralPath, $Algorithm)
            $hash = & $script:realHash -LiteralPath $LiteralPath
            $script:hashCalls++
            if ($script:hashCalls -eq 2) { [IO.File]::Delete($LiteralPath) }
            return $hash
        }
        $script:p2Result = $null
        & { $ErrorActionPreference = 'Continue'
            $script:p2Result = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\a.txt' -RemoteItem $remote -RemoteItemProvided -NoStateSave -KnownEntry $known } 2>$null
        Assert ($script:hashCalls -eq 2) "The upload hashed the file $($script:hashCalls) times instead of 2."
        Assert ($script:p2Result.Failed -eq 1 -and $script:p2Result.Pushed -eq 0) "A vanished file was reported Pushed=$($script:p2Result.Pushed) Failed=$($script:p2Result.Failed)."
    }

    Invoke-Case 'P2 a new file gone right after its upload is an error, not a created file' {
        $config = New-Library 'p2-create'
        [IO.File]::WriteAllText((Join-Path $config.SourceRoot 'docs\new.txt'), 'new')
        function Write-CloudLog { }
        function Send-CloudFile { return [pscustomobject]@{ id = 'n'; eTag = 'e' } }
        function Invoke-CloudGraph { return $null }
        function Get-RemoteItem { param($DriveId, $RelativePath) return [pscustomobject]@{ id = 'n'; eTag = 'e'; size = 3; file = [pscustomobject]@{} } }
        function Test-RemoteMatchesLocal { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::Delete($LocalPath); return $true }
        $script:p2Result = $null
        & { $ErrorActionPreference = 'Continue'
            $script:p2Result = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\new.txt' -RemoteItem $null -RemoteItemProvided -AutoCreateIfRemoteMissing -NoStateSave } 2>$null
        Assert ($script:p2Result.Failed -eq 1 -and $script:p2Result.Pushed -eq 0) "A vanished new file was reported Pushed=$($script:p2Result.Pushed) Failed=$($script:p2Result.Failed)."
    }

    Invoke-Case 'P2 a file gone during a manual upload or a pull is reported as missing' {
        $config = New-Library 'p2-missing'
        $script:p2a = Join-Path $config.SourceRoot 'docs\a.txt'
        $script:p2b = Join-Path $config.SourceRoot 'docs\b.txt'
        [IO.File]::WriteAllText($script:p2a, 'local a'); [IO.File]::WriteAllText($script:p2b, 'local b')
        function Write-CloudLog { }
        function Send-CloudFile { param($DriveId, $RelativePath, $LocalPath, $RemoteItem) [IO.File]::Delete($LocalPath); return [pscustomobject]@{ id = 'r'; eTag = 'e2' } }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) [IO.File]::WriteAllText($LocalPath, 'cloud'); [IO.File]::Delete($script:p2b) }
        function Get-RemoteItem { param($DriveId, $RelativePath) New-Remote }
        $script:p2Result = $null; $script:p2Failure = ''
        $signature = Get-CloudLocalSignature (Get-Item -LiteralPath $script:p2b)
        & { $ErrorActionPreference = 'Continue'
            $script:p2Result = Invoke-CloudPathRepair -Config $config -RelativePath 'docs\a.txt' -RemoteItem (New-Remote) -RemoteItemProvided -ResolveWith Local -NoStateSave
            try { $null = Invoke-CloudPullFile -Config $config -RelativePath 'docs\b.txt' -RemoteItem (New-Remote) -ExpectedSignature $signature }
            catch { $script:p2Failure = $_.Exception.Message } } 2>$null
        Assert ($script:p2Result.Failed -eq 1 -and ([string]@($script:p2Result.Errors)[0]).Contains($script:p2a)) "The manual upload did not report the missing file: $(@($script:p2Result.Errors) -join '; ')"
        Assert ($script:p2Failure.Contains($script:p2b)) "The pull did not report the missing file: '$($script:p2Failure)'."
    }

    # ST-6. A process killed during a state save leaves its temporary file; after a good read the
    # engine removes its own leftovers older than an hour, and nothing else.
    Invoke-Case 'ST-6 leftover temporary files of killed saves are removed after a good read' {
        $folder = Join-Path $scratch 'st6'
        [void][IO.Directory]::CreateDirectory($folder)
        $path = Join-Path $folder 'state.json'
        function Write-CloudLog { }
        Save-CloudState -State (Read-CloudState -Path $path) -Path $path
        function New-Leftover([string]$Name, [switch]$Fresh) {
            $file = Join-Path $folder $Name
            [IO.File]::WriteAllText($file, '{"Files":{')
            if (-not $Fresh) { [IO.File]::SetLastWriteTimeUtc($file, [DateTime]::UtcNow.AddHours(-2)) }
            return $file
        }
        $guid = { [guid]::NewGuid().ToString('N') }
        $orphan = New-Leftover ('.state.json.' + (& $guid) + '.tmp')
        $fresh = New-Leftover ('.state.json.' + (& $guid) + '.tmp') -Fresh
        $others = @((New-Leftover '.state.json.tmp'), (New-Leftover ('.other.json.' + (& $guid) + '.tmp')),
            (New-Leftover ('state.json.' + (& $guid) + '.tmp')), (New-Leftover ('.state.json.' + (& $guid) + '.tmp.keep')),
            (New-Leftover ('.state.json.' + (& $guid).ToUpperInvariant() + '.tmp')), (New-Leftover ('.state.json.' + (& $guid) + '.restoring')))
        $null = Read-CloudState -Path $path
        Assert (-not [IO.File]::Exists($orphan)) 'A leftover temporary file older than an hour was not removed.'
        Assert ([IO.File]::Exists($fresh)) 'A temporary file younger than an hour (a save in progress) was removed.'
        foreach ($other in $others) { Assert ([IO.File]::Exists($other)) "A file that is not a leftover of this state was removed: $([IO.Path]::GetFileName($other))" }
        # A state file that cannot be read removes nothing.
        $second = New-Leftover ('.state.json.' + (& $guid) + '.tmp')
        [IO.File]::WriteAllBytes($path, (New-Object byte[] 64))
        [IO.File]::Delete($path + '.last-good')
        try { $null = Read-CloudState -Path $path } catch { }
        Assert ([IO.File]::Exists($second)) 'A leftover was removed although the state file could not be read.'
    }
}
finally {
    $env:LOCALAPPDATA = $savedLocalAppData
    Remove-Item -LiteralPath ('\\?\' + $scratch) -Recurse -Force -ErrorAction SilentlyContinue
}
if ($script:failures -gt 0) { "FAIL: $($script:failures) of $($script:cases) audit-2 local-file cases failed."; exit 1 }
"PASS: $($script:cases) audit-2 local-file cases (no live data changed)."
