param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
. (Join-Path $SourceRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function New-HttpFailure([int]$Status, [string]$Message = "HTTP $Status") {
    $exception = [InvalidOperationException]::new($Message)
    $exception | Add-Member NoteProperty ResponseStatusCode $Status
    return $exception
}
# HttpWebRequest failures reach PowerShell wrapped: MethodInvocationException -> (WebException).
function New-WrappedHttpFailure([int]$Status) {
    return [Management.Automation.MethodInvocationException]::new('Exception calling "GetResponse"', (New-HttpFailure $Status))
}
$scratch = Join-Path $env:TEMP ('OdsmEngineFixes-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $scratch | Out-Null
$savedLocalAppData = $env:LOCALAPPDATA
$env:LOCALAPPDATA = Join-Path $scratch 'appdata'
$scenarios = 0
try {
    $uploadFile = Join-Path $scratch 'upload.bin'
    [IO.File]::WriteAllBytes($uploadFile, [byte[]](1, 2, 3, 4, 5))

    # 1. A new-file simple upload keeps fail-on-conflict in the content URI.
    & {
        $script:uris = @()
        function Ensure-RemoteFolder { return 'parent' }
        function Assert-CloudUploadedName { }
        function Invoke-CloudGraph { param($Method, $Uri, $Body, $Headers, $InputFilePath) $script:uris += @($Uri); return @{ id = 'new' } }
        $null = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $uploadFile -RemoteItem $null
        Assert ($script:uris.Count -eq 1 -and $script:uris[0].EndsWith('?@microsoft.graph.conflictBehavior=fail')) "New-file upload URI lost conflictBehavior=fail: $($script:uris -join ', ')"
        Assert ($script:uris[0] -like '*/items/parent:/file.bin:/content?*') "New-file upload URI is not addressed by parent: $($script:uris[0])"
    }
    $scenarios++

    # 5. Updating an existing item by ID does not walk the cloud folder chain.
    & {
        $script:folderLookups = 0; $script:uris = @()
        function Ensure-RemoteFolder { $script:folderLookups++; return 'parent' }
        function Invoke-CloudGraph { param($Method, $Uri, $Body, $Headers, $InputFilePath) $script:uris += @($Uri); return @{ id = 'existing' } }
        $null = Send-CloudFile -DriveId d -RelativePath 'a\b\c\file.bin' -LocalPath $uploadFile -RemoteItem @{ id = 'existing'; eTag = 'e1' }
        Assert ($script:folderLookups -eq 0) 'Update by item ID still resolved the parent folder chain.'
        Assert ($script:uris.Count -eq 1 -and $script:uris[0] -like '*/items/existing/content') "Update URI is not the item content URI: $($script:uris -join ', ')"
        $null = Send-CloudFile -DriveId d -RelativePath 'a\b\c\file.bin' -LocalPath $uploadFile -RemoteItem $null
        Assert ($script:folderLookups -eq 1) 'A new item no longer resolves its parent folder.'
    }
    $scenarios++

    # 4a. A wrapped HTTP failure (MethodInvocationException -> inner) reports the inner status.
    & {
        Assert ((Get-CloudResponseStatus (New-WrappedHttpFailure 409)) -eq 409) 'Wrapped 409 was read as another status.'
        Assert ((Get-CloudResponseStatus (New-HttpFailure 503)) -eq 503) 'Direct status is no longer read.'
        Assert ((Get-CloudResponseStatus ([InvalidOperationException]::new('no status'))) -eq 0) 'An exception without a status did not read as 0.'
    }
    $scenarios++

    # 4b. An upload-session chunk is retried at the same range on 5xx when the session still
    #     expects that range, but a 409 fails at once with its status still readable by the
    #     "OneDrive is uploading it" handling.
    & {
        $script:chunks = @()
        function Start-Sleep { param($Seconds, $Milliseconds) }
        function Write-CloudLog { param($Message) }
        function Invoke-CloudGraph { param($Method, $Uri) return @{ uploadUrl = 'https://upload.invalid/session' } }
        function Get-CloudUploadSessionNextOffset { param($UploadUrl, $What) return [long]0 }
        function Send-CloudChunk {
            param($UploadUrl, $Buffer, $Count, $Offset, $Total)
            $script:chunks += @($Offset)
            if ($script:chunks.Count -le 2) { throw (New-WrappedHttpFailure 503) }
            return @{ id = 'done' }
        }
        $done = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $uploadFile -RemoteItem @{ id = 'existing'; eTag = 'e1' } -ForceUploadSession
        Assert ($done.id -eq 'done' -and $script:chunks.Count -eq 3 -and @($script:chunks | Where-Object { $_ -ne 0 }).Count -eq 0) "Chunk was not retried at the same range: $($script:chunks -join ',')"

        $script:chunks = @()
        function Send-CloudChunk { param($UploadUrl, $Buffer, $Count, $Offset, $Total) $script:chunks += @($Offset); throw (New-WrappedHttpFailure 503) }
        $failure = $null
        try { Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $uploadFile -RemoteItem @{ id = 'existing'; eTag = 'e1' } -ForceUploadSession } catch { $failure = $_ }
        Assert ($null -ne $failure -and $script:chunks.Count -eq 3) "Chunk retries were not bounded at 3: $($script:chunks.Count)"

        $script:chunks = @()
        function Send-CloudChunk { param($UploadUrl, $Buffer, $Count, $Offset, $Total) $script:chunks += @($Offset); throw (New-WrappedHttpFailure 409) }
        $failure = $null
        try { Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $uploadFile -RemoteItem @{ id = 'existing'; eTag = 'e1' } -ForceUploadSession } catch { $failure = $_ }
        Assert ($script:chunks.Count -eq 1) '409 on a chunk was retried.'
        Assert ((Get-CloudResponseStatus $failure.Exception) -eq 409) '409 on the final chunk was not readable by the caller.'
    }
    $scenarios++

    # 2. An expired saved delta link (410 Gone) is cleared and the scan restarts once from a fresh delta.
    & {
        $script:uris = @(); $script:logs = @(); $script:saved = 0
        function Write-CloudLog { param($Message) $script:logs += @($Message) }
        function Save-CloudState { param($State, $Path) $script:saved++ }
        function Invoke-CloudGraph {
            param($Method, $Uri)
            $script:uris += @($Uri)
            if ($Uri -like 'https://saved.invalid/*') { throw (New-HttpFailure 410 'resyncRequired: the delta token has expired') }
            return [pscustomobject]@{ value = @(); '@odata.deltaLink' = 'https://graph.microsoft.com/v1.0/new-delta' }
        }
        $state = Read-CloudState -Path (Join-Path $scratch 'absent.json')
        $state.RemoteDeltaLink = 'https://saved.invalid/delta'
        $state.RemoteDeltaNextLink = 'https://saved.invalid/next'
        $paths = @(Get-CloudRemoteChangedPaths -Config ([pscustomobject]@{ DriveId = 'drive' }) -State $state)
        Assert ($paths.Count -eq 0) 'Fresh delta produced unexpected paths.'
        Assert ($script:uris.Count -eq 2 -and $script:uris[0] -eq 'https://saved.invalid/next' -and $script:uris[1] -like 'https://graph.microsoft.com/v1.0/drives/drive/root/delta?*') "Delta did not restart from the root: $($script:uris -join ', ')"
        Assert ($state.RemoteDeltaNextLink -eq '' -and $state.RemoteDeltaLink -eq 'https://graph.microsoft.com/v1.0/new-delta') 'Saved delta links were not reset and replaced.'
        Assert ($script:saved -eq 1) 'Reset delta cursor was not saved.'
        Assert (@($script:logs | Where-Object { $_ -like 'WARN*delta*' }).Count -eq 1) 'Delta reset was not logged as a warning.'

        # A failing fresh request still throws, and a non-resync failure of a saved link is not swallowed.
        function Invoke-CloudGraph { param($Method, $Uri) $script:uris += @($Uri); throw (New-HttpFailure 410) }
        $script:uris = @()
        $state.RemoteDeltaLink = ''; $state.RemoteDeltaNextLink = ''
        $failure = ''
        try { $null = Get-CloudRemoteChangedPaths -Config ([pscustomobject]@{ DriveId = 'drive' }) -State $state } catch { $failure = $_.Exception.Message }
        Assert ($failure -and $script:uris.Count -eq 1) 'A failing fresh delta request did not throw.'
        $script:uris = @()
        $state.RemoteDeltaLink = 'https://saved.invalid/delta'
        $failure = ''
        try { $null = Get-CloudRemoteChangedPaths -Config ([pscustomobject]@{ DriveId = 'drive' }) -State $state } catch { $failure = $_.Exception.Message }
        Assert ($failure -and $script:uris.Count -eq 2) 'Saved link and fresh restart failing did not throw after one restart.'
        function Invoke-CloudGraph { param($Method, $Uri) $script:uris += @($Uri); throw (New-HttpFailure 401) }
        $script:uris = @()
        $state.RemoteDeltaLink = 'https://saved.invalid/delta'
        $failure = ''
        try { $null = Get-CloudRemoteChangedPaths -Config ([pscustomobject]@{ DriveId = 'drive' }) -State $state } catch { $failure = $_.Exception.Message }
        Assert ($failure -and $script:uris.Count -eq 1 -and $state.RemoteDeltaLink -eq 'https://saved.invalid/delta') 'A 401 on a saved link reset the delta cursor.'
    }
    $scenarios++

    # 3. A delta item without parentReference.path resolves by RemoteId through a once-built index.
    & {
        function Write-CloudLog { param($Message) }
        function Save-CloudState { param($State, $Path) }
        $state = Read-CloudState -Path (Join-Path $scratch 'absent.json')
        $state.Files['A\one.dwg'] = @{ RemoteId = 'id-1'; ETag = 'e1' }
        $state.Files['B\two.dwg'] = @{ RemoteId = 'id-2'; ETag = 'e2' }
        $state.Files['C\three.dwg'] = @{ RemoteId = 'id-3'; ETag = 'e3' }
        $config = [pscustomobject]@{ DriveId = 'drive'; SourceRoot = 'C:\lib' }
        $index = @{}
        $item = [pscustomobject]@{ id = 'ID-2'; name = 'two.dwg'; file = @{}; eTag = 'e2-new'; parentReference = [pscustomobject]@{ id = 'p' } }
        Assert ((Get-CloudDeltaRelativePath -Config $config -State $state -Item $item -IdIndex $index) -eq 'B\two.dwg') 'Delta item did not resolve by RemoteId.'
        Assert ($null -ne $index.ById -and $index.ById.Count -eq 3) 'RemoteId index was not built once.'
        $built = $index.ById
        Assert ((Get-CloudDeltaRelativePath -Config $config -State $state -Item ([pscustomobject]@{ id = 'id-9'; name = 'x' }) -IdIndex $index) -eq '') 'Unknown RemoteId resolved to a path.'
        Assert ([object]::ReferenceEquals($built, $index.ById)) 'RemoteId index was rebuilt for a second item.'
        Assert ((Get-CloudDeltaRelativePath -Config $config -State $state -Item $item) -eq 'B\two.dwg') 'Unindexed lookup no longer matches.'

        function Invoke-CloudGraph {
            param($Method, $Uri)
            return [pscustomobject]@{ '@odata.deltaLink' = 'https://graph.microsoft.com/v1.0/d2'; value = @(
                [pscustomobject]@{ id = 'id-2'; name = 'two.dwg'; file = @{}; eTag = 'e2-new'; parentReference = [pscustomobject]@{ id = 'p' } },
                [pscustomobject]@{ id = 'id-3'; name = 'three.dwg'; file = @{}; eTag = 'e3'; parentReference = [pscustomobject]@{ id = 'p' } }) }
        }
        $paths = @(Get-CloudRemoteChangedPaths -Config $config -State $state)
        Assert ($paths.Count -eq 1 -and $paths[0] -eq 'B\two.dwg') "Delta change was not queued by RemoteId: $($paths -join ', ')"
    }
    $scenarios++

    # 6/7. Pull work files always use the extended-length form; a manual pull keeps the replaced
    #      local file in the recovery folder, an automatic pull removes it.
    & {
        $root = Join-Path $scratch 'lib'
        New-Item -ItemType Directory -Path $root | Out-Null
        $config = [pscustomobject]@{ DriveId = 'drive'; SourceRoot = $root }
        $remote = [pscustomobject]@{ id = 'r1'; eTag = 'e1'; file = @{}; size = 5 }
        $script:downloadPaths = @(); $script:logs = @()
        function Write-CloudLog { param($Message) $script:logs += @($Message) }
        function Get-RemoteItem { param($DriveId, $RelativePath) return $remote }
        function Save-CloudRemoteContent { param($DriveId, $RemoteItem, $LocalPath) $script:downloadPaths += @($LocalPath); [IO.File]::WriteAllText($LocalPath, 'cloud') }
        # Parent of about 220 characters: the work files would exceed MAX_PATH without the prefix.
        $deep = 'Project ' + ('x' * (215 - $root.Length - 9))
        $relative = $deep + '\drawing.dwg'
        $full = Resolve-CloudLocalFilePath -Config $config -RelativePath $relative
        Assert (-not $full.StartsWith('\\?\')) 'Test path should be below the extended-path threshold.'
        New-Item -ItemType Directory -Path (Join-Path $root $deep) | Out-Null
        [IO.File]::WriteAllText($full, 'local')

        $pulled = Invoke-CloudPullFile -Config $config -RelativePath $relative -RemoteItem $remote -KeepLocalBackup
        Assert ([IO.File]::ReadAllText($pulled.FullName) -eq 'cloud') 'Manual pull did not replace the local file.'
        Assert ($script:downloadPaths[0].StartsWith('\\?\') -and $script:downloadPaths[0].Length -gt 260) "Pull temporary file was not extended-length: $($script:downloadPaths[0])"
        $recoveryRoot = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\recovery'
        $kept = @(Get-ChildItem -LiteralPath ('\\?\' + $recoveryRoot) -Recurse -File)
        Assert ($kept.Count -eq 1 -and $kept[0].Name -eq 'drawing.dwg' -and [IO.File]::ReadAllText($kept[0].FullName) -eq 'local') 'Manual pull did not keep the previous local file in the recovery folder.'
        Assert ((ConvertFrom-CloudExtendedPath $kept[0].FullName) -match ('\\recovery\\\d{8}-\d{6}\\' + [regex]::Escape($relative) + '$')) "Recovery path is not <stamp>\<relative path>: $($kept[0].FullName)"
        Assert (@($script:logs | Where-Object { $_ -like 'RECOVERY*' }).Count -eq 1) 'Recovery path was not logged.'
        Assert (@(Get-ChildItem -LiteralPath (Join-Path $root $deep) -Force | Where-Object { $_.Name -like '.onedrive-sync-monitor-*' }).Count -eq 0) 'Manual pull left a work file beside the drawing.'

        [IO.File]::WriteAllText($full, 'local2')
        $null = Invoke-CloudPullFile -Config $config -RelativePath $relative -RemoteItem $remote
        Assert ([IO.File]::ReadAllText($full) -eq 'cloud') 'Automatic pull did not replace the local file.'
        Assert (@(Get-ChildItem -LiteralPath ('\\?\' + $recoveryRoot) -Recurse -File).Count -eq 1) 'Automatic pull wrote a recovery copy.'
        Assert (@(Get-ChildItem -LiteralPath (Join-Path $root $deep) -Force | Where-Object { $_.Name -like '.onedrive-sync-monitor-*' }).Count -eq 0) 'Automatic pull left its backup beside the drawing.'
    }
    $scenarios++

    # 8. JSON writes keep the replaced file as .last-good; Read-CloudState falls back to it on a parse failure.
    & {
        $script:logs = @()
        function Write-CloudLog { param($Message) $script:logs += @($Message) }
        $path = Join-Path $scratch 'state\cloud-backup-state.json'
        $first = Read-CloudState -Path $path; $first.LastFailure = 'first'
        Save-CloudState -State $first -Path $path
        Assert (-not (Test-Path -LiteralPath ($path + '.last-good'))) 'A first write created a .last-good copy.'
        $second = Read-CloudState -Path $path; $second.LastFailure = 'second'
        Save-CloudState -State $second -Path $path
        Assert ((Read-CloudState -Path $path).LastFailure -eq 'second') 'Streamed state was not written.'
        Assert ((Read-CloudState -Path ($path + '.last-good')).LastFailure -eq 'first') 'Previous state was not kept as .last-good.'
        Assert (@(Get-ChildItem -LiteralPath (Split-Path -Parent $path) -Force | Where-Object { $_.Name -like '*.tmp*' }).Count -eq 0) 'JSON write left temporary files.'

        [IO.File]::WriteAllBytes($path, (New-Object byte[] 4096))
        $recovered = Read-CloudState -Path $path
        Assert ($recovered.LastFailure -eq 'first') 'Zero-filled state did not fall back to .last-good.'
        Assert (@($script:logs | Where-Object { $_ -like 'WARN*last-good*' }).Count -eq 1) 'State fallback was not logged as a warning.'

        $live = try { (Read-CloudStateDocument -Path $path).LastFailure } catch { 'unreadable' }
        Assert ($live -eq 'first') "Fallback did not restore the good copy to the live file (live file: $live)."
        Assert ((Get-Item -LiteralPath ($path + '.corrupt')).Length -eq 4096) 'Damaged state was not kept as .corrupt.'

        [IO.File]::WriteAllBytes($path, (New-Object byte[] 4096))
        Remove-Item -LiteralPath ($path + '.last-good') -Force
        $failure = ''
        try { $null = Read-CloudState -Path $path } catch { $failure = $_.Exception.Message }
        Assert ($failure) 'Unreadable state without .last-good did not fail.'

        $plain = Join-Path $scratch 'state\settings.json'
        Write-CloudJsonFile -Value @{ Version = 1 } -Path $plain
        Write-CloudJsonFile -Value @{ Version = 2 } -Path $plain
        Assert ((Get-Content -LiteralPath $plain -Raw | ConvertFrom-Json).Version -eq 2) 'Non-stream JSON was not written.'
        Assert ((Get-Content -LiteralPath ($plain + '.last-good') -Raw | ConvertFrom-Json).Version -eq 1) 'Non-stream JSON did not keep .last-good.'
    }
    $scenarios++
}
finally {
    $env:LOCALAPPDATA = $savedLocalAppData
    Remove-Item -LiteralPath ('\\?\' + $scratch) -Recurse -Force -ErrorAction SilentlyContinue
}
"PASS: $scenarios engine fix scenarios (no live data changed)."
