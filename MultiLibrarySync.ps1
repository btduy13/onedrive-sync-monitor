[CmdletBinding()]
param(
    [switch]$DiscoverOnly, [switch]$Once, [switch]$Enable, [switch]$Disable,
    [switch]$VerifyWrite, [switch]$Authenticate, [switch]$LoadFunctionsOnly,
    [string]$DataRoot = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\libraries'),
    [string]$LibraryId = ''
)
$ErrorActionPreference = 'Stop'
$multiArguments = @{DiscoverOnly=$DiscoverOnly; Once=$Once; Enable=$Enable; Disable=$Disable; VerifyWrite=$VerifyWrite; Authenticate=$Authenticate; LoadFunctionsOnly=$LoadFunctionsOnly; DataRoot=$DataRoot; LibraryId=$LibraryId}
. (Join-Path $PSScriptRoot 'Find-CompanyBackupSource.ps1') -LoadFunctionsOnly
. (Join-Path $PSScriptRoot 'OneDriveCloudBackup.ps1') -LoadFunctionsOnly
foreach($argumentName in $multiArguments.Keys){Set-Variable -Name $argumentName -Value $multiArguments[$argumentName]}

function Get-SyncMappings {
    param($Evidence = (Get-CompanyBackupRegistryEvidence))
    $rows = @{}; $roots = @($Evidence.Accounts | ForEach-Object { $_.UserFolder })
    foreach ($provider in $Evidence.Providers) {
        $url = ConvertTo-CompanyBackupUrl $provider.UrlNamespace
        $root = ConvertTo-CompanyBackupPath $provider.MountPoint
        if (-not $url -or -not $root) { continue }
        $owners = @($Evidence.Accounts | Where-Object {
            $_.Scopes.ContainsKey($provider.ScopeId) -and
            (ConvertTo-CompanyBackupPath ([string]$_.Scopes[$provider.ScopeId])) -ieq $root
        })
        $tenantIds = @($owners | ForEach-Object { ConvertTo-CompanyBackupTenant $_.TenantId } | Select-Object -Unique)
        $kind = if (([uri]$url).AbsolutePath -like '/personal/*') { 'OneDriveBusiness' } else { 'SharePoint' }
        $status = 'Discovered'
        if ($owners.Count -eq 0 -or $tenantIds.Count -ne 1 -or -not $tenantIds[0]) { $status = 'MappingUnverified' }
        foreach ($tenant in @($provider.TenantIds)) {
            if ((ConvertTo-CompanyBackupTenant $tenant) -ne $tenantIds[0]) { $status = 'MappingConflict' }
        }
        $blockedRoots = if ($kind -eq 'OneDriveBusiness') { @($roots | Where-Object { $_ -ine $root }) } else { $roots }
        if (-not (Test-CompanyBackupSafePath -Path $root -AccountRoots $blockedRoots)) { $status = 'SourceUnavailable' }
        $key = $url + '|' + $root.ToLowerInvariant()
        if ($rows.ContainsKey($key)) { continue }
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $id = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($key)))).Replace('-','').ToLowerInvariant().Substring(0,24) }
        finally { $sha.Dispose() }
        $rows[$key] = [pscustomobject]@{ Id=$id; Name=(Split-Path $root -Leaf); SourceRoot=$root;
            LibraryWebUrl=$url; TenantId=($tenantIds | Select-Object -First 1);
            Account=($owners | Select-Object -First 1).Account; Kind=$kind; Status=$status }
    }
    $all = @($rows.Values)
    # Only a verified mapping can block another one. A lingering registry entry for an old
    # mount point (left after OneDrive is re-linked) is SourceUnavailable or MappingUnverified;
    # counting it would mark the live mapping for the same URL as a conflict and never sync it.
    # Taken before the loop, because the loop itself changes Status. A stale row keeps its own
    # status rather than becoming a conflict.
    $verified = @($all | Where-Object { $_.Status -eq 'Discovered' })
    foreach ($row in $verified) {
        foreach ($other in $verified) {
            if ($row.Id -eq $other.Id) { continue }
            if ($row.SourceRoot -ieq $other.SourceRoot -or $row.SourceRoot.StartsWith($other.SourceRoot+'\',[StringComparison]::OrdinalIgnoreCase) -or
                ($row.LibraryWebUrl -eq $other.LibraryWebUrl -and $row.SourceRoot -ine $other.SourceRoot)) { $row.Status='MappingConflict' }
        }
    }
    return @($all | Sort-Object SourceRoot)
}

function Save-LibraryJson {
    param($Value,[string]$Path)
    Write-CloudJsonFile -Value $Value -Path $Path -Depth 12
}

# The summary holds a few KB per library; anything this large is leftover bloat, not data.
$script:LibrarySummaryMaxBytes=16MB

function Read-LibraryJson {
    param([string]$Path,[long]$MaxBytes=0)
    # Older versions re-encoded the summary on every write until it reached gigabytes; such a
    # file takes minutes and gigabytes of memory to read, so a caller can treat it as damaged.
    if($MaxBytes -gt 0 -and (New-Object IO.FileInfo $Path).Length -gt $MaxBytes){throw "JSON file is larger than $MaxBytes bytes: $Path"}
    # Write-CloudJsonFile writes UTF-8 without a BOM. Get-Content in Windows PowerShell 5.1
    # reads that as Windows-1252, so an en dash or Vietnamese name comes back garbled and
    # grows each time the text is written back. UTF8 decoding also drops a BOM if present.
    return ([IO.File]::ReadAllText($Path,[Text.Encoding]::UTF8) | ConvertFrom-Json)
}

function New-LibraryPathSet {
    param([object[]]$Paths=@())
    # Paths compare without case, like the PowerShell list operators (-ne, -contains) did.
    $set=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach($path in $Paths){if($null -ne $path){[void]$set.Add([string]$path)}}
    return ,$set
}

function Remove-LibraryListPaths {
    param([object[]]$List,$Remove)
    # One pass with a set lookup. Filtering the whole list once per removed path
    # (@($list) -ne $path) is quadratic on a queue of tens of thousands of files.
    $kept=New-Object 'System.Collections.Generic.List[string]'
    foreach($path in $List){if($null -ne $path -and -not $Remove.Contains([string]$path)){$kept.Add([string]$path)}}
    return ,$kept.ToArray()
}

function Add-LibraryListPaths {
    param([object[]]$List,[object[]]$Add)
    # Same result as (@($list)+@($add) | Select-Object -Unique): order kept, first copy wins.
    $seen=New-LibraryPathSet
    $out=New-Object 'System.Collections.Generic.List[string]'
    foreach($path in @($List)+@($Add)){if($null -ne $path -and $seen.Add([string]$path)){$out.Add([string]$path)}}
    return ,$out.ToArray()
}

function Publish-LibraryReport {
    param($Report,[string]$Root)
    # Called under the supervisor mutex, including foreground write verification.
    # Merge by ID so progress for one library never drops the other libraries.
    Save-LibraryJson ([pscustomobject]$Report) (Join-Path (Join-Path $Root $Report.Id) 'status.json')
    $summaryPath=Join-Path $Root 'status.json'
    $others=@()
    if(Test-Path -LiteralPath $summaryPath){
        # A damaged summary is treated as absent: it is rewritten below, and the other
        # libraries publish their own rows again on their next cycle.
        try{
            $summary=Read-LibraryJson $summaryPath -MaxBytes $script:LibrarySummaryMaxBytes
            $others=@($summary.Libraries | Where-Object {$_ -and $_.Id -ne $Report.Id})
        }catch{$others=@()}
    }
    Save-LibraryJson ([pscustomobject]@{CheckedUtc=[DateTime]::UtcNow.ToString('o');Libraries=@($others)+@([pscustomobject]$Report)}) $summaryPath
}

function Publish-LibraryProgress {
    param($Report,[string]$Root,[string]$Stage,[string]$Item='')
    $Report.Status='InProgress'; $Report.Stage=$Stage; $Report.CurrentItem=$Item
    $Report.CheckedUtc=[DateTime]::UtcNow.ToString('o')
    $Report.LastProgressUtc=$Report.CheckedUtc
    Publish-LibraryReport -Report $Report -Root $Root
}

function Resolve-SyncLibrary {
    param($Mapping)
    $target = [pscustomobject]@{ TargetType=$Mapping.Kind; AuthMode='Delegated'; Account=$Mapping.Account;
        TenantId=$Mapping.TenantId; SourceRoot=$Mapping.SourceRoot; LibraryWebUrl=$Mapping.LibraryWebUrl;
        SyncMode='BidirectionalRepair'; DriveId=''; SiteId='' }
    Connect-CloudGraph -Config $target -UseCachedAuthentication
    if ($Mapping.Kind -eq 'SharePoint') {
        $location = Get-SharePointLibraryLocation -Url ($Mapping.LibraryWebUrl+'/Forms/AllItems.aspx')
        $drive = Resolve-SharePointLibraryDrive -Location $location
        $target.DriveId=$drive.DriveId; $target.SiteId=$drive.SiteId
    } else {
        $drive = Invoke-CloudGraph -Method GET -Uri 'https://graph.microsoft.com/v1.0/me/drive'
        if ((ConvertTo-CompanyBackupUrl $drive.webUrl) -ne $Mapping.LibraryWebUrl) { throw 'Cloud drive URL differs from the registered local mapping.' }
        $target.DriveId=$drive.id
    }
    if (-not $target.DriveId) { throw 'No verified cloud drive.' }
    return $target
}

function Test-LibraryWriteAccess {
    param($Target,[string]$Folder)
    # A unique non-sensitive probe is the evidence of actual write access, not token scope alone.
    $name = 'OneDriveMonitor-PermissionProbe-'+[guid]::NewGuid().ToString('N')+'.txt'
    $file = Join-Path $Folder $name
    $remoteId=''
    $verified=$false
    try {
        New-Item -ItemType Directory -Path $Folder -Force | Out-Null
        [IO.File]::WriteAllText($file,('OneDrive Monitor permission check '+[DateTime]::UtcNow.ToString('o')))
        $result=Send-CloudFile -DriveId $Target.DriveId -RelativePath $name -LocalPath $file -RemoteItem $null
        $remoteId=[string]$result.id
        if (-not (Test-RemoteMatchesLocal -DriveId $Target.DriveId -RemoteItem $result -LocalPath $file)) { throw 'Write/readback probe failed.' }
        $verified=$true
        return [pscustomobject]@{ DriveId=$Target.DriveId; Account=$Target.Account; TenantId=$Target.TenantId; VerifiedUtc=[DateTime]::UtcNow.ToString('o') }
    }
    finally {
        $cleanupError=''
        if(-not $remoteId){
            try {
                $remote=Get-RemoteItem -DriveId $Target.DriveId -RelativePath $name
                if($remote){$remoteId=[string]$remote.id}
            } catch { }
        }
        if($remoteId){
            try {
                $uri='https://graph.microsoft.com/v1.0/drives/{0}/items/{1}' -f
                    [Uri]::EscapeDataString($Target.DriveId),[Uri]::EscapeDataString($remoteId)
                Invoke-CloudGraph -Method DELETE -Uri $uri | Out-Null
            } catch { $cleanupError='Cloud probe cleanup failed: '+$_.Exception.Message }
        }
        if(Test-Path -LiteralPath $file -PathType Leaf){
            try { Remove-Item -LiteralPath $file -Force -ErrorAction Stop }
            catch { if(-not $cleanupError){$cleanupError='Local probe cleanup failed: '+$_.Exception.Message} }
        }
        if($verified -and $cleanupError){throw $cleanupError}
    }
}

function Test-OwnedPermissionProbeFile {
    param($Item)
    if($null -eq $Item -or $Item.PSIsContainer -or $Item.Name -cnotmatch '^OneDriveMonitor-PermissionProbe-[a-f0-9]{32}\.txt$' -or $Item.Length -gt 1024){return $false}
    try {
        return [IO.File]::ReadAllText((ConvertTo-CloudExtendedPath $Item.FullName)).StartsWith('OneDrive Monitor permission check ',[StringComparison]::Ordinal)
    } catch { return $false }
}

function Clear-LibraryPermissionProbeArtifacts {
    param($Target,[string]$Folder)
    $removed=0
    foreach($local in @(Get-ChildItem -LiteralPath $Folder -Filter 'OneDriveMonitor-PermissionProbe-*.txt' -File -ErrorAction SilentlyContinue)){
        if(-not(Test-OwnedPermissionProbeFile $local)){continue}
        try {
            $remote=Get-RemoteItem -DriveId $Target.DriveId -RelativePath $local.Name
            # A similarly named user file must never be removed. Clean the
            # cloud copy only when it still exactly matches this app-owned probe.
            if($remote -and -not(Test-RemoteMatchesLocal -DriveId $Target.DriveId -RemoteItem $remote -LocalPath $local.FullName)){continue}
            if($remote){
                $uri='https://graph.microsoft.com/v1.0/drives/{0}/items/{1}' -f
                    [Uri]::EscapeDataString($Target.DriveId),[Uri]::EscapeDataString([string]$remote.id)
                Invoke-CloudGraph -Method DELETE -Uri $uri | Out-Null
            }
            Remove-Item -LiteralPath $local.FullName -Force -ErrorAction Stop
            $removed++
        } catch {
            # Permission probes are non-production artifacts. Leave an item for
            # a later safe retry rather than hiding a failed cleanup operation.
        }
    }
    return $removed
}

# Paths the user chose to skip from the dashboard, loaded per library from ignored.json.
$script:LibraryUserIgnored=$null

function Get-LibraryUserIgnored {
    param([string]$Folder)
    $set=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $file=Join-Path $Folder 'ignored.json'
    if(Test-Path -LiteralPath $file -PathType Leaf){
        # Enumerate the parsed array directly: PowerShell 5.1 emits it as one pipeline object.
        try{foreach($path in (Read-LibraryJson $file)){if($path -is [string] -and $path){[void]$set.Add($path)}}}
        catch{}
    }
    return ,$set
}

function Test-LibraryIgnoredPath {
    param([string]$Path)
    if($null -ne $script:LibraryUserIgnored -and $script:LibraryUserIgnored.Contains($Path)){return $true}
    if($null -ne $script:LibrarySyncOptions -and (Get-LibraryFileClass -Path $Path) -eq 'Excluded'){return $true}
    $leaf=$Path.Substring($Path.LastIndexOf('\')+1)
    return ($leaf -ieq 'desktop.ini' -or
        $leaf -match '^\.[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$' -or
        $Path -match '(^|\\)\.git(\\|$)')
}

function Test-LibraryAddressablePath {
    param([string]$Path)
    # Company document paths commonly exceed the legacy MAX_PATH limit. They
    # are supported through the extended-path resolver; only blank paths are invalid.
    return -not [string]::IsNullOrWhiteSpace($Path)
}

function Get-LibraryWorkStatus {
    param([int]$ErrorCount,[int]$Pending,[int]$Tracked,[int]$ScanRemainingFolders,[int]$ReviewCount=0)
    # Only a durable review item needs human action.  A transport or file race
    # is kept in the retry queue and must not be displayed as a conflict.
    if($ReviewCount -gt 0){return 'NeedsReview'}
    if($ErrorCount -gt 0){return 'Retrying'}
    if($Pending -gt 0){return 'Pending'}
    if($ScanRemainingFolders -gt 0){return 'Scanning'}
    if($Tracked -gt 0){return 'Monitoring'}
    return 'BaselineRequired'
}

function Test-LibraryReviewRequired {
    param([string]$ErrorText)
    foreach($reason in @(
        'Cloud folder conflict unresolved',
        'Cloud path is not a verified folder',
        'Local and cloud versions have no verified common baseline',
        'Local and cloud versions both changed',
        'Local deletion conflicts with a cloud change',
        'Local file was deleted independently',
        'Cloud file was deleted independently',
        'Cloud-only file has no verified baseline',
        'Cloud-only local file has no downloadable cloud version',
        'Local-only file has no verified baseline',
        'Cloud item changed during create-only upload; review required',
        'OneDrive conflict copy is not uploaded by the supervisor',
        'Cloud stored the upload under a different name',
        'Cloud file appeared during create-only upload with different content',
        'Cloud file is absent without a verified baseline',
        'Local path is a folder',
        'Local destination is a folder',
        'Cloud path is a folder',
        'Cloud item is not a downloadable file',
        'Local destination parent is missing',
        'exceeds Microsoft''s 400-character SharePoint/OneDrive'
    )){if($ErrorText.Contains($reason)){return $true}}
    return $false
}

function Select-LibraryMissingReports {
    param($Prior,$Mappings)
    # OneDrive gives a library a new id each time it is re-linked. An old id whose folder or
    # SharePoint library is synced again under a current mapping was replaced, not lost.
    $current=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach($m in @($Mappings)){
        if($m.SourceRoot){[void]$current.Add('path:'+([string]$m.SourceRoot).TrimEnd('\'))}
        if($m.LibraryWebUrl){[void]$current.Add('url:'+[Uri]::UnescapeDataString([string]$m.LibraryWebUrl).TrimEnd('/'))}
    }
    foreach($old in @($Prior)){
        if(-not $old -or $old.Id -in @($Mappings.Id)){continue}
        if(($old.SourceRoot -and $current.Contains('path:'+([string]$old.SourceRoot).TrimEnd('\'))) -or
            ($old.LibraryWebUrl -and $current.Contains('url:'+[Uri]::UnescapeDataString([string]$old.LibraryWebUrl).TrimEnd('/')))){continue}
        [pscustomobject]@{Id=$old.Id;Name=$old.Name;SourceRoot=$old.SourceRoot;LibraryWebUrl=$old.LibraryWebUrl;
            Status='MappingMissing';CheckedUtc=[DateTime]::UtcNow.ToString('o');FilesTracked=$old.FilesTracked;Pending=$old.Pending;Pushed=0;Pulled=0;Error='Local mapping is no longer reported by OneDrive.'}
    }
}

function Clear-LibraryAbandonedReviewPaths {
    param($Target,$State,[string]$Folder='',[int]$MaxPaths=10,[int]$MaxSeconds=15,[scriptblock]$OnProgress)
    # A review item is only safe to remove when neither side contains the file.
    # This handles a short-lived test/temporary folder that was deleted by both
    # the local client and Graph after it was observed by the watcher or delta.
    # A few are checked per cycle from a rotating start (own cursor per library), so every
    # review item is eventually re-checked, not only the first few in the list.
    $removed=0
    $paths=@($State.ReviewPaths)
    if($paths.Count -eq 0){return $removed}
    if($null -eq $script:LibraryAbandonedCursor){$script:LibraryAbandonedCursor=@{}}
    $start=[int]$script:LibraryAbandonedCursor[$Folder] % $paths.Count
    $count=[Math]::Min($MaxPaths,$paths.Count)
    $timer=[Diagnostics.Stopwatch]::StartNew()
    for($i=0;$i -lt $count;$i++){
        if($timer.Elapsed.TotalSeconds -ge $MaxSeconds){break}
        $script:LibraryAbandonedCursor[$Folder]=($start+$i+1) % $paths.Count
        $path=[string]$paths[($start+$i) % $paths.Count]
        if($OnProgress){& $OnProgress $path}
        try{
            $local=Resolve-CloudLocalFilePath $Target $path
            if(Test-Path -LiteralPath $local -PathType Leaf){continue}
            if(Clear-LibraryGonePath -Target $Target -State $State -Path $path){$removed++}
        }catch{
            # A transient Graph failure must leave the review item intact.
        }
    }
    return $removed
}

function Update-LibraryReviewPaths {
    param($Target,$State,[string]$Folder,[int]$MaxPaths=20,[int]$MaxSeconds=15,[scriptblock]$OnProgress)
    # A review item waits for a person, unless the two copies become identical (OneDrive
    # finished syncing, or someone fixed it by hand). Re-check a few each cycle, in rotation,
    # and record a baseline for the ones that now match. Different copies stay for review.
    $resolved=0
    # A path-limit review is re-measured: it goes back to the queue once the path fits
    # (shortened by hand, or flagged by the old URL-encoded count before 1.7.25).
    # The lists are rebuilt once at the end, not once per path: thousands of requeued
    # reviews against a long queue made that quadratic.
    $requeued=New-Object 'System.Collections.Generic.List[string]'
    $requeuedSet=New-LibraryPathSet
    if($null -ne $State.ReviewReasons){
        foreach($path in @($State.ReviewPaths)){
            if(([string]$State.ReviewReasons[[string]$path]).Contains('400-character') -and (Test-CloudServerPathSupported -Config $Target -RelativePath $path)){
                if($requeuedSet.Add([string]$path)){$requeued.Add([string]$path)}
                $State.ReviewReasons.Remove($path) | Out-Null
                Write-CloudLog "REVIEW-REQUEUED $path (cloud path is within the 400-character limit)"
                $resolved++
            }
        }
    }
    if($requeued.Count){
        $State.ReviewPaths=Remove-LibraryListPaths $State.ReviewPaths $requeuedSet
        $State.PendingPaths=Add-LibraryListPaths $State.PendingPaths $requeued.ToArray()
    }
    $paths=@($State.ReviewPaths)
    if($paths.Count -eq 0){return $resolved}
    if($null -eq $script:LibraryReviewCursor){$script:LibraryReviewCursor=@{}}
    $start=[int]$script:LibraryReviewCursor[$Folder]
    $count=[Math]::Min($MaxPaths,$paths.Count)
    $cleared=New-LibraryPathSet
    $timer=[Diagnostics.Stopwatch]::StartNew()
    for($i=0;$i -lt $count;$i++){
        if($timer.Elapsed.TotalSeconds -ge $MaxSeconds){break}
        $script:LibraryReviewCursor[$Folder]=$start+$i+1
        $path=[string]$paths[($start+$i)%$paths.Count]
        if($OnProgress){& $OnProgress $path}
        try{
            $local=Resolve-CloudLocalFilePath -Config $Target -RelativePath $path
            $item=Get-CloudLocalFileItemIfPresent -LiteralPath $local
            if($null -eq $item -or $item.PSIsContainer -or -not(Test-LocalContentPresent -Item $item)){continue}
            if(Test-LibraryFileBusy -FullPath $local -Item $item){continue}
            $remote=Get-RemoteItem -DriveId $Target.DriveId -RelativePath $path
            if($null -eq $remote -or $null -eq $remote.file){continue}
            if(-not(Test-RemoteMatchesLocal -DriveId $Target.DriveId -RemoteItem $remote -LocalPath $local)){continue}
            # The file must not have changed while it was compared.
            $after=Get-CloudLocalFileItemIfPresent -LiteralPath $local
            if($null -eq $after -or (Get-CloudLocalSignature $after) -ne (Get-CloudLocalSignature $item)){continue}
            $State.Files[$path]=New-CloudFileStateEntry -Signature (Get-CloudLocalSignature $item) -RemoteItem $remote -ContentHash ((Get-CloudFileHash -LiteralPath $local).Hash)
            [void]$cleared.Add($path)
            $State.ReviewReasons.Remove($path) | Out-Null
            Write-CloudLog "REVIEW-CLEARED $path (local and cloud copies are identical)"
            $resolved++
        }catch{
            # A Graph or file error leaves the item for the next pass.
        }
    }
    if($cleared.Count){
        $State.ReviewPaths=Remove-LibraryListPaths $State.ReviewPaths $cleared
        $State.PendingPaths=Remove-LibraryListPaths $State.PendingPaths $cleared
    }
    return $resolved
}

function Clear-LibraryGonePath {
    param($Target,$State,[string]$Path,$PendingRemovals)
    # A caller clearing many paths passes a set as PendingRemovals and filters the queue once.
    $local=Resolve-CloudLocalFilePath $Target $Path
    if(Test-Path -LiteralPath $local -PathType Leaf){return $false}
    $remote=Get-RemoteItem -DriveId $Target.DriveId -RelativePath $Path
    # The repair engine operates on files. FileSystemWatcher can report a
    # deleted or renamed directory after it has disappeared locally; treating
    # that structural event as a file leads to a permanent “Cloud path is a
    # folder” retry. Leave folder synchronization to OneDrive and discard only
    # this non-file work item.
    if($remote -and -not $remote.folder){return $false}
    $State.Files.Remove($Path) | Out-Null
    if($null -ne $PendingRemovals){[void]$PendingRemovals.Add($Path)}
    else{$State.PendingPaths=Remove-LibraryListPaths $State.PendingPaths (New-LibraryPathSet @($Path))}
    if(@($State.ReviewPaths) -contains $Path){$State.ReviewPaths=Remove-LibraryListPaths $State.ReviewPaths (New-LibraryPathSet @($Path))}
    $State.ReviewReasons.Remove($Path) | Out-Null
    return $true
}

function Clear-LibraryIgnoredPaths {
    param($State,[string]$Folder='')
    # Checking every tracked file costs seconds on a large library, and tracked files only
    # become ignored when the ignore list or excluded patterns change. Check them all on the
    # first cycle and after such a change; otherwise check only the queued and review paths.
    $fingerprint=(@(if($script:LibraryUserIgnored){$script:LibraryUserIgnored | Sort-Object}) -join '|')+'#'+(@(if($script:LibrarySyncOptions){$script:LibrarySyncOptions.ExcludedPatterns}) -join '|')
    if($null -eq $script:LibraryIgnoreFingerprint){$script:LibraryIgnoreFingerprint=@{}}
    $candidates=if(-not $Folder -or $script:LibraryIgnoreFingerprint[$Folder] -cne $fingerprint){@($State.Files.Keys)+@($State.PendingPaths)+@($State.ReviewPaths)}else{@($State.PendingPaths)+@($State.ReviewPaths)}
    $ignoredPaths=@($candidates | Where-Object {Test-LibraryIgnoredPath ([string]$_)})
    $ignored=New-LibraryPathSet $ignoredPaths
    if($Folder){$script:LibraryIgnoreFingerprint[$Folder]=$fingerprint}
    if($ignored.Count){
        # Ignoring a folder can match thousands of queued files: filter each list once.
        foreach($path in $ignoredPaths){
            $State.Files.Remove([string]$path) | Out-Null
            $State.ReviewReasons.Remove([string]$path) | Out-Null
        }
        $State.PendingPaths=Remove-LibraryListPaths $State.PendingPaths $ignored
        $State.ReviewPaths=Remove-LibraryListPaths $State.ReviewPaths $ignored
    }
    return $ignored.Count
}

function New-LibraryScanState {
    param([Parameter(Mandatory = $true)][string]$SourceRoot)
    return [pscustomobject]@{
        # Version 3 records a complete OneDrive-aware traversal. Earlier
        # checkpoints may have skipped cloud reparse-point folders.
        SchemaVersion = 3
        SourceRoot = (ConvertFrom-CloudExtendedPath $SourceRoot).TrimEnd('\')
        Queue = @('')
        Index = 0
        KnownIndex = 0
        InitialCompleted = $false
        InitialEntriesVisited = [long]0
        InitialFoldersVisited = [long]0
    }
}

function Move-LibraryScanRecovery {
    param([Parameter(Mandatory = $true)][string]$ScanFile)
    $stamp = [DateTime]::UtcNow.ToString('yyyyMMdd-HHmmssfff')
    $recovery = $ScanFile + '.recovery-' + $stamp + '-' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.json'
    Move-Item -LiteralPath $ScanFile -Destination $recovery -Force -ErrorAction Stop
    return $recovery
}

function Read-LibraryScanState {
    param(
        [Parameter(Mandatory = $true)][string]$ScanFile,
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [long]$MaxBytes = 67108864
    )
    $normalRoot = (ConvertFrom-CloudExtendedPath $SourceRoot).TrimEnd('\')
    if (-not (Test-Path -LiteralPath $ScanFile -PathType Leaf)) {
        return New-LibraryScanState -SourceRoot $normalRoot
    }

    $item = Get-Item -LiteralPath $ScanFile -Force -ErrorAction Stop
    if ($item.Length -gt $MaxBytes) {
        Move-LibraryScanRecovery -ScanFile $ScanFile | Out-Null
        return New-LibraryScanState -SourceRoot $normalRoot
    }

    try {
        $scan = [IO.File]::ReadAllText($ScanFile, [Text.Encoding]::UTF8) | ConvertFrom-Json -ErrorAction Stop
    }
    catch {
        Move-LibraryScanRecovery -ScanFile $ScanFile | Out-Null
        return New-LibraryScanState -SourceRoot $normalRoot
    }

    # A checkpoint without source provenance can refer to a previous mount
    # layout. Reusing it could scan the wrong relative paths, so restart the
    # metadata-only baseline rather than touching a user file incorrectly.
    $sameRoot = $scan.PSObject.Properties['SourceRoot'] -and
        ([string]$scan.SourceRoot).TrimEnd('\').Equals($normalRoot, [StringComparison]::OrdinalIgnoreCase)
    $currentSchema = if($scan.PSObject.Properties['SchemaVersion']){[int]$scan.SchemaVersion}else{0}
    if (-not $sameRoot -or $currentSchema -lt 3) {
        Move-LibraryScanRecovery -ScanFile $ScanFile | Out-Null
        return New-LibraryScanState -SourceRoot $normalRoot
    }
    if (-not $scan.PSObject.Properties['InitialCompleted']) { $scan | Add-Member -NotePropertyName InitialCompleted -NotePropertyValue $false }
    if (-not $scan.PSObject.Properties['InitialEntriesVisited']) { $scan | Add-Member -NotePropertyName InitialEntriesVisited -NotePropertyValue ([long]0) }
    if (-not $scan.PSObject.Properties['InitialFoldersVisited']) { $scan | Add-Member -NotePropertyName InitialFoldersVisited -NotePropertyValue ([long]0) }
    return $scan
}

function Test-LibraryInitialScanComplete {
    param([string]$Folder)
    try { return [bool]((Read-LibraryJson (Join-Path $Folder 'scan.json')).InitialCompleted) } catch { return $false }
}

function Get-LibraryLocalChangedPaths {
    param($Target,[string]$Folder,$State,[int]$MaxEntries=100,[int]$MaxSeconds=8,[int]$MaxInitialEntries=0)
    $scanFile=Join-Path $Folder 'scan.json'
    $scan=Read-LibraryScanState -ScanFile $scanFile -SourceRoot $Target.SourceRoot
    $entryBudget=if(-not $scan.InitialCompleted -and $MaxInitialEntries -gt 0){$MaxInitialEntries}else{$MaxEntries}
    $queue=New-Object 'System.Collections.Generic.List[string]'
    foreach($part in @($scan.Queue)){$queue.Add([string]$part)}
    if($queue.Count -eq 0){$queue.Add('');$scan.Index=0}
    # Advance a cursor instead of shifting every queued folder on completion.
    # A large document library can have tens of thousands of pending folders.
    $queueHead=0
    $changed=New-Object 'System.Collections.Generic.List[string]'
    # Untracked files OneDrive already synced only need a baseline recorded. A library with a
    # build or package folder (node_modules, .venv) has tens of thousands of them, so each scan
    # hands over at most this many; the next scan continues with the ones still untracked.
    $baselineBudget=1000
    $count=0; $until=[DateTime]::UtcNow.AddSeconds($MaxSeconds)
    $cachedRelative=$null;$cachedEntries=$null;$cachedPosition=0
    [void](Get-LibraryCloudFilesState -Path $Target.SourceRoot)
    try {
        while($queueHead -lt $queue.Count -and $count -lt $entryBudget -and [DateTime]::UtcNow -lt $until){
            $relative=[string]$queue[$queueHead]
            if($relative -and -not(Test-LibraryAddressablePath $relative)){
                $queueHead++;$scan.Index=0;$cachedRelative=$null
                if(-not $scan.InitialCompleted){$scan.InitialFoldersVisited=[int]$scan.InitialFoldersVisited+1}
                continue
            }
            $directory=if($relative){Resolve-CloudLocalFilePath -Config $Target -RelativePath $relative}else{$Target.SourceRoot}
            if(-not(Test-Path -LiteralPath $directory -PathType Container)){
                # A missing library root must not look like an empty, fully scanned library.
                if(-not $relative){throw 'Library source root is missing; scan state retained.'}
                $queueHead++;$scan.Index=0
                if(-not $scan.InitialCompleted){$scan.InitialFoldersVisited=[int]$scan.InitialFoldersVisited+1}
                continue
            }
            # One unreadable folder (access denied, path too long, transient lock)
            # must not abort the whole pass and leave the cursor stuck on it forever.
            $folderDone=$false
            try{
                if($cachedRelative -cne $relative){
                    # One native listing per folder returns name, size, date, link and OneDrive
                    # state together. Links are never queued, so a queued folder is always below a
                    # checked parent and needs no separate parent-path check.
                    $cachedEntries=$null
                    $cachedEntries=[OdsmCloudFiles]::ListDirectory((ConvertTo-CloudExtendedPath $directory))
                    $cachedPosition=[int]$scan.Index
                    $cachedRelative=$relative
                }
                if($cachedPosition -ge $cachedEntries.Length){$folderDone=$true}
            }catch{
                # An unreadable root is a blocking fault, not an empty library.
                if(-not $relative){throw}
                $folderDone=$true
            }
            if($folderDone){
                $queueHead++;$scan.Index=0;$cachedRelative=$null;$cachedEntries=$null
                if(-not $scan.InitialCompleted){$scan.InitialFoldersVisited=[int]$scan.InitialFoldersVisited+1}
                continue
            }
            $entry=$cachedEntries[$cachedPosition]; $cachedPosition++
            $scan.Index=[int]$scan.Index+1;$count++
            $name=$entry.Name
            $path=if($relative){$relative+'\'+$name}else{$name}
            # OneDrive items are reparse points with a cloud tag; a real junction or symlink
            # could point back into the tree and is never followed or synced.
            if($entry.IsLink){continue}
            if($entry.IsDirectory){
                if($name -ine '.git' -and -not($script:LibraryUserIgnored -and $script:LibraryUserIgnored.Contains($path))){$queue.Add($path)}
                continue
            }
            if(-not $entry.ContentPresent -or $name.StartsWith('~$') -or $name.EndsWith('.tmp') -or $name.StartsWith('.onedrive-sync-monitor') -or (Test-LibraryIgnoredPath $path)){continue}
            $previous=$State.Files[$path]
            if(-not $previous -and $entry.CloudState -ge 0 -and ($entry.CloudState -band 0x8)){
                if($baselineBudget -gt 0){$baselineBudget--;$changed.Add($path)}
            }
            elseif(-not $previous -or [string]$previous.Signature -ne $entry.Signature -or -not $previous.ETag){$changed.Add($path)}
            # OneDrive placeholder (0x1) without IN_SYNC (0x8): OneDrive still owes this file.
            elseif($entry.CloudState -ge 0 -and ($entry.CloudState -band 0x1) -and -not($entry.CloudState -band 0x8)){$changed.Add($path)}
        }
    }
    finally { $cachedEntries=$null }
    # Re-check tracked files by size and modified time (no content read). The first cycle after
    # the supervisor starts checks all of them, so edits made while it was stopped or restarting
    # (the watcher was not running) are not left for the slow rolling scan; later cycles check
    # 1,000 in rotation. A cheap .NET stat keeps 30,000 files to a few seconds.
    $known=@($State.Files.Keys | Sort-Object)
    if($null -eq $script:LibraryKnownSweepDone){$script:LibraryKnownSweepDone=@{}}
    $knownBudget=if($script:LibraryKnownSweepDone.ContainsKey($Folder)){[Math]::Min(1000,$known.Count)}else{$known.Count}
    for($i=0;$i -lt $knownBudget;$i++){
        $index=([int]$scan.KnownIndex+$i)%$known.Count
        $path=[string]$known[$index]
        if(-not(Test-LibraryAddressablePath $path) -or (Test-LibraryIgnoredPath $path)){continue}
        try{$info=New-Object IO.FileInfo (ConvertTo-CloudExtendedPath (Resolve-CloudLocalFilePath -Config $Target -RelativePath $path))}catch{continue}
        if(-not $info.Exists){$changed.Add($path); continue}
        # Online-only placeholders are OneDrive's; only files with local content are compared.
        if(([int]$info.Attributes -band 0x441000) -ne 0){continue}
        $entry=$State.Files[$path]
        if(('{0}|{1}' -f $info.Length,$info.LastWriteTimeUtc.Ticks) -ne [string]$entry.Signature){$changed.Add($path)}
    }
    $script:LibraryKnownSweepDone[$Folder]=$true
    if($known.Count){$scan.KnownIndex=([int]$scan.KnownIndex+$knownBudget)%$known.Count}
    if(-not $scan.InitialCompleted){
        $scan.InitialEntriesVisited=[long]$scan.InitialEntriesVisited+$count
        if($queueHead -eq $queue.Count){$scan.InitialCompleted=$true}
    }
    $scan.Queue=@($queue.GetRange($queueHead,$queue.Count-$queueHead).ToArray());Save-LibraryJson $scan $scanFile
    $unique=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    return @($changed.ToArray() | Where-Object {$unique.Add($_)})
}

# ---- Background folder scans ----------------------------------------------------------
# Each library is scanned in its own background runspace while the sync loop keeps
# transferring, so a large library is not limited to a few seconds of scanning per cycle.
$script:LibraryScanAsync = $false
$script:LibraryScanJobs = @{}
$script:LibraryScanPool = $null

function Clear-LibraryMemory {
    # Each cycle loads and drops full copies of large state files. Compact the large-object
    # heap once per cycle so the freed memory goes back to Windows instead of staying reserved.
    [Runtime.GCSettings]::LargeObjectHeapCompactionMode = [Runtime.GCLargeObjectHeapCompactionMode]::CompactOnce
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
}

function New-LibrarySessionState {
    param([switch]$NoGraph)
    # Workers get this script's functions and the Graph module (the signed-in Graph session
    # is shared by the whole process). Folder scans never call Graph, so they skip the module.
    $sessionState = [Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $graphModule = Get-Module Microsoft.Graph.Authentication | Select-Object -First 1
    if ($graphModule -and -not $NoGraph) { $sessionState.ImportPSModule(@($graphModule.Path)) }
    foreach ($function in @(Get-ChildItem function: | Where-Object { $_.ScriptBlock.File -and ($_.ScriptBlock.File -like '*OneDriveCloudBackup.ps1' -or $_.ScriptBlock.File -like '*MultiLibrarySync.ps1') })) {
        $sessionState.Commands.Add((New-Object Management.Automation.Runspaces.SessionStateFunctionEntry($function.Name, $function.Definition)))
    }
    return $sessionState
}

function Start-LibraryBackgroundScan {
    param($Target, [string]$Folder, $State, [int]$Seconds = 120)
    if ($script:LibraryScanJobs.ContainsKey($Folder)) { return }
    if (-not $script:LibraryScanPool -or $script:LibraryScanPool.RunspacePoolStateInfo.State -ne 'Opened') {
        $script:LibraryScanPool = [runspacefactory]::CreateRunspacePool(1, 3, (New-LibrarySessionState -NoGraph), $Host)
        $script:LibraryScanPool.Open()
    }
    $knownDone = $null -ne $script:LibraryKnownSweepDone -and $script:LibraryKnownSweepDone.ContainsKey($Folder)
    $shell = [powershell]::Create(); $shell.RunspacePool = $script:LibraryScanPool
    [void]$shell.AddScript({
        param($Target, $Folder, $State, $Options, $UserIgnored, $KnownDone, $Root, $Seconds)
        $global:DataRoot = $Root
        $global:LibrarySyncOptions = $Options
        $global:LibraryUserIgnored = $UserIgnored
        $global:LibraryKnownSweepDone = @{}
        if ($KnownDone) { $global:LibraryKnownSweepDone[$Folder] = $true }
        ,@(Get-LibraryLocalChangedPaths -Target $Target -Folder $Folder -State $State -MaxEntries 200000 -MaxInitialEntries 400000 -MaxSeconds $Seconds)
    }).AddArgument($Target).AddArgument($Folder).AddArgument($State).AddArgument($script:LibrarySyncOptions).AddArgument($script:LibraryUserIgnored).AddArgument($knownDone).AddArgument($DataRoot).AddArgument($Seconds)
    $script:LibraryScanJobs[$Folder] = [pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke(); Started = [DateTime]::UtcNow }
}

function Receive-LibraryBackgroundScan {
    param([string]$Folder)
    # Returns the paths found by a finished scan of this library, or nothing while it runs.
    if (-not $script:LibraryScanJobs.ContainsKey($Folder)) { return @() }
    $job = $script:LibraryScanJobs[$Folder]
    if (-not $job.Handle.IsCompleted) { return @() }
    $script:LibraryScanJobs.Remove($Folder)
    try {
        $output = @($job.Shell.EndInvoke($job.Handle))
        foreach ($problem in @($job.Shell.Streams.Error)) { Write-LibrarySupervisorFault $problem }
        if ($null -eq $script:LibraryKnownSweepDone) { $script:LibraryKnownSweepDone = @{} }
        $script:LibraryKnownSweepDone[$Folder] = $true
        return @($output | ForEach-Object { $_ } | Where-Object { $_ -is [string] })
    } catch {
        Write-LibrarySupervisorFault $_
        return @()
    } finally { $job.Shell.Dispose() }
}

# ---- File classes, end-of-day sweep and parallel transfers --------------------------

$script:LibrarySyncOptions = $null

function Get-LibrarySyncOptions {
    # Preferences live in the monitor's config.json; every value has a safe default.
    $options = [pscustomobject]@{
        HandoffMinutes = 10
        TransferThreads = 4
        EndOfDayHour = 18
        # Lock and cache files: never synced by this tool (OneDrive stalls on these too).
        ExcludedPatterns = @('*.dwl', '*.dwl2', '*.lck', '~$*', '*.tmp', 'Thumbs.db', '*.nwc')
        # Rewritten on every save or held open all day: synced once, after EndOfDayHour.
        EndOfDayExtensions = @('.bak', '.sv$', '.mdf', '.ldf')
        # Drawings and native design/office files go to the front of the queue.
        PriorityExtensions = @('.dwg', '.dwt', '.dxf', '.dws', '.rvt', '.rfa', '.rte', '.nwd', '.nwf', '.ifc', '.dgn', '.step', '.stp', '.sldprt', '.sldasm', '.xlsx', '.xlsm', '.xls', '.docx', '.doc', '.pdf', '.pptx')
    }
    $configPath = Join-Path (Split-Path -Parent $DataRoot) 'config.json'
    try {
        $raw = Read-LibraryJson $configPath
        if ($null -ne $raw.HandoffMinutes) { $options.HandoffMinutes = [Math]::Min(240, [Math]::Max(1, [int]$raw.HandoffMinutes)) }
        if ($null -ne $raw.TransferThreads) { $options.TransferThreads = [Math]::Min(8, [Math]::Max(1, [int]$raw.TransferThreads)) }
        if ($null -ne $raw.EndOfDayHour) { $options.EndOfDayHour = [Math]::Min(23, [Math]::Max(0, [int]$raw.EndOfDayHour)) }
        foreach ($name in 'ExcludedPatterns', 'EndOfDayExtensions', 'PriorityExtensions') {
            $value = $raw.$name
            if ($null -ne $value) {
                $list = @(@($value) -join ',' -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
                if ($name -ne 'ExcludedPatterns') { $list = @($list | ForEach-Object { if ($_.StartsWith('.')) { $_.ToLowerInvariant() } else { '.' + $_.ToLowerInvariant() } }) }
                $options.$name = $list
            }
        }
    } catch { }
    return $options
}

function Update-LibrarySyncOptions { $script:LibrarySyncOptions = Get-LibrarySyncOptions; return $script:LibrarySyncOptions }

function Get-LibraryHandoffMinutes {
    $options = if ($script:LibrarySyncOptions) { $script:LibrarySyncOptions } else { Get-LibrarySyncOptions }
    return [int]$options.HandoffMinutes
}

function Get-LibraryFileClass {
    param([string]$Path, $Options = $script:LibrarySyncOptions)
    if ($null -eq $Options) { $Options = Get-LibrarySyncOptions }
    $leaf = $Path.Substring($Path.LastIndexOf('\') + 1)
    foreach ($pattern in @($Options.ExcludedPatterns)) { if ($leaf -like $pattern) { return 'Excluded' } }
    $extension = [IO.Path]::GetExtension($leaf).ToLowerInvariant()
    if ($extension -and $extension -in @($Options.EndOfDayExtensions)) { return 'EndOfDay' }
    if ($extension -and $extension -in @($Options.PriorityExtensions)) { return 'Priority' }
    return 'Normal'
}

function Test-LibraryEndOfDaySweepDue {
    param($State, [int]$Hour, [DateTime]$Now = (Get-Date))
    # Due from Hour:00 each day until one full pass has run. If the PC was off at that
    # time, the pass runs at the first cycle after it starts again.
    $todayMark = $Now.Date.AddHours($Hour)
    $mark = if ($Now -ge $todayMark) { $todayMark } else { $todayMark.AddDays(-1) }
    $last = $null
    $parsed = [DateTime]::MinValue
    if ($State.LastEveningSweepUtc -and [DateTime]::TryParse([string]$State.LastEveningSweepUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) { $last = $parsed.ToLocalTime() }
    return ($null -eq $last -or $last -lt $mark)
}

function Get-LibraryQueueOrder {
    param([string[]]$Paths, [bool]$EndOfDayOpen)
    # Priority files first, everything else in arrival order, end-of-day files last.
    $rank = @{ Priority = 0; Normal = 1; EndOfDay = 2; Excluded = 3 }
    if ($EndOfDayOpen) { $rank.EndOfDay = 1 }
    # Stable bucket order; no per-path objects or sort, so a long queue stays cheap.
    $buckets = @(0..3 | ForEach-Object { New-Object 'System.Collections.Generic.List[string]' })
    foreach ($path in @($Paths)) { $buckets[$rank[(Get-LibraryFileClass -Path $path)]].Add($path) }
    $ordered = New-Object 'System.Collections.Generic.List[string]'
    foreach ($bucket in $buckets) { $ordered.AddRange($bucket) }
    return $ordered.ToArray()
}

function Get-LibraryExamineOrder {
    param($Paths, [int]$PriorityCount, [int]$Budget = 2000, [string]$Folder = '')
    # Files still waiting for OneDrive keep their queue position, so a fixed window of the
    # first $Budget files would examine the same files every cycle and never reach the rest.
    # Priority files (the first $PriorityCount) still come first; whatever does not fit in
    # the budget is visited from a rotating start, kept per library and per segment.
    $total = [int]$Paths.Count
    $order = New-Object 'System.Collections.Generic.List[string]'
    if ($total -le $Budget) { foreach ($path in $Paths) { $order.Add([string]$path) }; return ,$order.ToArray() }
    if ($null -eq $script:LibraryQueueCursor) { $script:LibraryQueueCursor = @{} }
    $PriorityCount = [Math]::Max(0, [Math]::Min($PriorityCount, $total))
    foreach ($segment in @(@{ Key = 'Priority'; Offset = 0; Length = $PriorityCount }, @{ Key = 'Other'; Offset = $PriorityCount; Length = $total - $PriorityCount })) {
        $room = $Budget - $order.Count
        if ($room -le 0 -or $segment.Length -le 0) { continue }
        if ($segment.Length -le $room) {
            for ($i = 0; $i -lt $segment.Length; $i++) { $order.Add([string]$Paths[$segment.Offset + $i]) }
            continue
        }
        $key = $Folder + '|' + $segment.Key
        $start = [int]$script:LibraryQueueCursor[$key] % $segment.Length
        for ($i = 0; $i -lt $room; $i++) { $order.Add([string]$Paths[$segment.Offset + (($start + $i) % $segment.Length)]) }
        $script:LibraryQueueCursor[$key] = ($start + $room) % $segment.Length
    }
    return ,$order.ToArray()
}

$script:LibraryTransferPool = $null
$script:LibraryTransferPoolSize = 0

function Get-LibraryTransferPool {
    param([int]$Threads)
    if ($script:LibraryTransferPool -and $script:LibraryTransferPoolSize -eq $Threads -and $script:LibraryTransferPool.RunspacePoolStateInfo.State -eq 'Opened') { return $script:LibraryTransferPool }
    if ($script:LibraryTransferPool) { try { $script:LibraryTransferPool.Dispose() } catch { } }
    $pool = [runspacefactory]::CreateRunspacePool(1, $Threads, (New-LibrarySessionState), $Host)
    $pool.Open()
    $script:LibraryTransferPool = $pool
    $script:LibraryTransferPoolSize = $Threads
    return $pool
}

function Invoke-LibraryTransfers {
    param($Target, [object[]]$Work, [int]$Threads, [int]$BudgetSeconds = 90)
    # Each work item: Path, KnownEntry, DeferDownload. Returns one result per started item.
    # Items not started before the time budget stay queued for the next cycle.
    $results = New-Object 'System.Collections.Generic.List[object]'
    if (-not $Work.Count) { return $results }
    $deadline = [DateTime]::UtcNow.AddSeconds($BudgetSeconds)
    $worker = {
        param($Target, $Path, $KnownEntry, $DeferDownload)
        try {
            Invoke-CloudPathRepair -Config $Target -RelativePath $Path -AutoCreateIfRemoteMissing -DeferCloudDownload:$DeferDownload -NoStateSave -KnownEntry $KnownEntry
        } catch {
            [pscustomobject]@{ Pushed = 0; Pulled = 0; Adopted = 0; Deferred = 0; Failed = 1; Errors = @("$Path`: $($_.Exception.Message)"); Path = $Path; FileTracked = ($null -ne $KnownEntry); FileEntry = $KnownEntry }
        }
    }
    if ($Threads -le 1 -or $Work.Count -eq 1) {
        foreach ($item in $Work) {
            if ([DateTime]::UtcNow -ge $deadline) { break }
            $results.Add((& $worker $Target $item.Path $item.KnownEntry ([bool]$item.DeferDownload)))
        }
        return $results
    }
    $pool = Get-LibraryTransferPool -Threads $Threads
    $running = New-Object System.Collections.ArrayList
    $next = 0
    while ($next -lt $Work.Count -or $running.Count) {
        while ($running.Count -lt $Threads -and $next -lt $Work.Count -and [DateTime]::UtcNow -lt $deadline) {
            $item = $Work[$next]; $next++
            $shell = [powershell]::Create(); $shell.RunspacePool = $pool
            [void]$shell.AddScript($worker).AddArgument($Target).AddArgument($item.Path).AddArgument($item.KnownEntry).AddArgument([bool]$item.DeferDownload)
            [void]$running.Add([pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke(); Path = $item.Path; KnownEntry = $item.KnownEntry })
        }
        if ([DateTime]::UtcNow -ge $deadline) { $next = $Work.Count }
        foreach ($job in $running.ToArray()) {
            if (-not $job.Handle.IsCompleted) { continue }
            try {
                $output = @($job.Shell.EndInvoke($job.Handle))
                $result = $output | Where-Object { $_ -and $_.PSObject.Properties['Failed'] } | Select-Object -Last 1
                # A worker that failed without a result changed nothing: keep the verified
                # baseline (FileTracked=$false would make the apply loop drop it).
                if (-not $result) { $result = [pscustomobject]@{ Pushed = 0; Pulled = 0; Adopted = 0; Deferred = 0; Failed = 1; Errors = @("$($job.Path): transfer worker returned no result"); Path = $job.Path; FileTracked = ($null -ne $job.KnownEntry); FileEntry = $job.KnownEntry } }
                $results.Add($result)
            } catch {
                $results.Add([pscustomobject]@{ Pushed = 0; Pulled = 0; Adopted = 0; Deferred = 0; Failed = 1; Errors = @("$($job.Path): $($_.Exception.Message)"); Path = $job.Path; FileTracked = ($null -ne $job.KnownEntry); FileEntry = $job.KnownEntry })
            } finally { $job.Shell.Dispose(); $running.Remove($job) }
        }
        if ($running.Count) { Start-Sleep -Milliseconds 150 }
    }
    return $results
}

# ---- Hand-off to the OneDrive app ---------------------------------------------
# The OneDrive app and this supervisor write to the same cloud items. Uploading a
# file while OneDrive is also uploading it makes OneDrive keep both versions as
# "<name>-<COMPUTER>" conflict copies. So OneDrive gets the first turn: the
# supervisor acts on a local file only when OneDrive reports it in sync (safe, nothing
# left to race) or when OneDrive has had HandoffMinutes, still has not synced it, and
# reports a stall. Conflict copies are never uploaded here.

function Get-LibraryCloudFilesState {
    param([string]$Path)
    # CF_PLACEHOLDER_STATE from the Windows Cloud Files API. 0x8 = IN_SYNC (the
    # green tick); 0 = not a OneDrive placeholder yet, i.e. not uploaded.
    # -1 means the state could not be read; callers treat that as "not in sync".
    if (-not ('OdsmCloudFiles' -as [type])) {
        try {
            Add-Type -ErrorAction Stop -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class OdsmCloudFiles {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct FindData {
        public uint Attributes;
        public System.Runtime.InteropServices.ComTypes.FILETIME Created, Accessed, Written;
        public uint SizeHigh, SizeLow, Reserved0, Reserved1;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string ShortName;
    }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr FindFirstFileW(string name, out FindData data);
    [DllImport("kernel32.dll")] static extern bool FindClose(IntPtr handle);
    [DllImport("cldapi.dll")] static extern uint CfGetPlaceholderStateFromFindData(ref FindData data);
    public static long State(string path) {
        try {
            FindData data; IntPtr handle = FindFirstFileW(path, out data);
            if (handle == new IntPtr(-1)) return -1;
            try { uint state = CfGetPlaceholderStateFromFindData(ref data); return state == 0xFFFFFFFF ? -1L : (long)state; }
            finally { FindClose(handle); }
        }
        catch (DllNotFoundException) { return -1; }
        catch (EntryPointNotFoundException) { return -1; }
    }
    // True for a reparse point that is not a OneDrive cloud item (junction, symlink, ...).
    // Cloud tags are IO_REPARSE_TAG_CLOUD_0..F: (tag & 0xFFFF0FFF) == 0x9000001A.
    public static bool IsNonCloudReparsePoint(string path) {
        FindData data; IntPtr handle = FindFirstFileW(path, out data);
        if (handle == new IntPtr(-1)) return true;
        try { return (data.Attributes & 0x400u) != 0 && (data.Reserved0 & 0xFFFF0FFFu) != 0x9000001Au; } finally { FindClose(handle); }
    }
    public sealed class Entry {
        public string Name; public bool IsDirectory; public bool IsLink; public bool ContentPresent;
        public long Length; public long LastWriteUtcTicks; public long CloudState; public string Signature;
    }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr FindFirstFileExW(string name, int infoLevel, out FindData data, int searchOp, IntPtr filter, int flags);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool FindNextFileW(IntPtr handle, out FindData data);
    // Lists one folder with a single FindFirstFileEx pass (basic info, large fetch). Throws on an
    // unreadable folder so the caller can skip it. Online-only and pinned state come from the
    // same data, so no per-file call is needed.
    public static Entry[] ListDirectory(string directory) {
        var list = new System.Collections.Generic.List<Entry>();
        FindData data;
        IntPtr handle = FindFirstFileExW(directory.TrimEnd('\\') + "\\*", 1, out data, 0, IntPtr.Zero, 2);
        if (handle == new IntPtr(-1)) {
            int error = Marshal.GetLastWin32Error();
            if (error == 2 || error == 18) return list.ToArray();
            throw new System.ComponentModel.Win32Exception(error);
        }
        try {
            do {
                if (data.Name == "." || data.Name == "..") continue;
                bool reparse = (data.Attributes & 0x400u) != 0;
                long ticks = DateTime.FromFileTimeUtc(((long)(uint)data.Written.dwHighDateTime << 32) | (uint)data.Written.dwLowDateTime).Ticks;
                long length = ((long)data.SizeHigh << 32) | data.SizeLow;
                uint state = 0xFFFFFFFF;
                try { state = CfGetPlaceholderStateFromFindData(ref data); } catch (DllNotFoundException) { } catch (EntryPointNotFoundException) { }
                list.Add(new Entry {
                    Name = data.Name,
                    IsDirectory = (data.Attributes & 0x10u) != 0,
                    IsLink = reparse && (data.Reserved0 & 0xFFFF0FFFu) != 0x9000001Au,
                    // Offline, recall-on-open and recall-on-data-access mark online-only items.
                    ContentPresent = (data.Attributes & 0x441000u) == 0,
                    Length = length, LastWriteUtcTicks = ticks,
                    CloudState = state == 0xFFFFFFFF ? -1L : (long)state,
                    Signature = length.ToString(System.Globalization.CultureInfo.InvariantCulture) + "|" + ticks.ToString(System.Globalization.CultureInfo.InvariantCulture)
                });
            } while (FindNextFileW(handle, out data));
        } finally { FindClose(handle); }
        return list.ToArray();
    }
}
'@
        } catch { return -1 }
    }
    return [long][OdsmCloudFiles]::State((ConvertTo-CloudExtendedPath $Path))
}

function Test-LibraryLinkEntry {
    param($Entry)
    # OneDrive files and folders are reparse points with a cloud tag (0x9000xx1A); only a
    # real junction, symlink or other non-cloud reparse point is a link to skip.
    if (([int]$Entry.Attributes -band 0x400) -eq 0) { return $false }
    if (-not ('OdsmCloudFiles' -as [type])) { [void](Get-LibraryCloudFilesState -Path $Entry.FullName) }
    if (-not ('OdsmCloudFiles' -as [type])) { return $true }
    return [OdsmCloudFiles]::IsNonCloudReparsePoint($Entry.FullName)
}


function Test-LibraryFileBusy {
    param([string]$FullPath, $Item)
    # FullPath can carry the \\?\ long-path prefix (paths of 248+ characters). Join-Path and
    # Test-Path cannot handle that prefix in Windows PowerShell 5.1 (Join-Path throws), so
    # build sibling paths as strings and test them with .NET, which accepts the prefix.
    $cut = $FullPath.LastIndexOf('\')
    $directory = if ($cut -ge 0) { $FullPath.Substring(0, $cut) } else { '.' }
    # An Office document being edited has a "~$" owner file beside it.
    $name = [string]$Item.Name
    foreach ($owner in @(('~$' + $name), $(if ($name.Length -gt 2) { '~$' + $name.Substring(2) }))) {
        if ($owner -and [IO.File]::Exists($directory + '\' + $owner)) { return $true }
    }
    # AutoCAD keeps a .dwl/.dwl2 lock file open beside a drawing while it is open. A lock file
    # left behind by a crash can be opened freely, so only a held lock counts.
    $base = [IO.Path]::GetFileNameWithoutExtension($name)
    foreach ($lock in @(($base + '.dwl'), ($base + '.dwl2'))) {
        $lockPath = $directory + '\' + $lock
        if (-not [IO.File]::Exists($lockPath)) { continue }
        try { $stream = [IO.File]::Open($lockPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read); $stream.Dispose() }
        catch [IO.IOException] { return $true }
        catch { }
    }
    # Sharing only reads fails while any application (CAD, Office, Plant 3D) has the file open
    # for writing, which is exactly when its content is still changing.
    try { $stream = [IO.File]::Open($FullPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read); $stream.Dispose(); return $false }
    catch [IO.IOException] { return $true }
    catch { return $false }
}

function Test-LibraryOneDriveStall {
    # Written by the alert monitor while OneDrive reports a sync stall or no progress.
    $signal = Join-Path $DataRoot 'onedrive-stall.json'
    try {
        if (-not (Test-Path -LiteralPath $signal -PathType Leaf)) { return $false }
        return ([DateTime]::UtcNow - (Get-Item -LiteralPath $signal).LastWriteTimeUtc).TotalMinutes -lt 5
    } catch { return $false }
}

function Get-LibraryStuckReason {
    param($Target, [string]$Path, $Decision)
    # Common reasons the OneDrive app stops on one file; the first match is reported.
    if ($Decision.Reason -eq 'open in an application') { return 'open in another application' }
    if ($Decision.Reason -like '*conflict copy*') { return 'OneDrive conflict copy: compare it with the original and keep one' }
    $leaf = Split-Path -Leaf $Path
    if ($leaf -match '["*:<>?|]' -or $leaf -match '[ .]$' -or $leaf -like '~$*' -or $Path -match '(^|\\)_vti_' -or
        $leaf -in @('.lock','desktop.ini') -or ([IO.Path]::GetFileNameWithoutExtension($leaf)) -match '^(CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])$') {
        return 'file name is not allowed by OneDrive'
    }
    if (-not (Test-CloudServerPathSupported -Config $Target -RelativePath $Path)) { return 'cloud path is longer than 400 characters' }
    try {
        $item = Get-CloudLocalFileItemIfPresent -LiteralPath (Resolve-CloudLocalFilePath -Config $Target -RelativePath $Path)
        if ($null -ne $item -and -not $item.PSIsContainer -and $item.Length -gt 250GB) { return 'larger than 250 GB' }
    } catch { }
    try {
        # 0 = not a OneDrive placeholder: OneDrive has not registered the file at all.
        if ((Get-LibraryCloudFilesState -Path (Resolve-CloudLocalFilePath -Config $Target -RelativePath $Path)) -eq 0) {
            return 'OneDrive has not picked up this file yet (check OneDrive sync issues)'
        }
    } catch { }
    if ([IO.Path]::GetExtension($leaf).ToLowerInvariant() -in @('.xlsx', '.xlsm', '.xlsb', '.xls', '.docx', '.docm', '.doc', '.pptx', '.pptm', '.ppt')) {
        return 'Office file held by Office upload or co-authoring (check OneDrive sync issues)'
    }
    return 'not synced by OneDrive (cause unknown; see OneDrive activity)'
}

function Get-LibraryHandoffSince {
    param($State, [string]$Path)
    if (-not $State.HandoffSince.ContainsKey($Path)) { return $null }
    $parsed = [DateTime]::MinValue
    if ([DateTime]::TryParse([string]$State.HandoffSince[$Path], [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) { return $parsed.ToUniversalTime() }
    return $null
}

function Get-LibraryUnsyncedSince {
    param($State, [string]$Path, [DateTime]$NowUtc)
    # First time this supervisor saw the file not synced by OneDrive (kept in the state).
    if ($null -eq $State.UnsyncedSince) { try { $State.UnsyncedSince = [hashtable]::new([StringComparer]::OrdinalIgnoreCase) } catch { return $NowUtc } }
    $parsed = [DateTime]::MinValue
    if ($State.UnsyncedSince.ContainsKey($Path) -and [DateTime]::TryParse([string]$State.UnsyncedSince[$Path], [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) {
        return $parsed.ToUniversalTime()
    }
    $State.UnsyncedSince[$Path] = $NowUtc.ToString('o')
    return $NowUtc
}

function Get-LibraryHandoffDecision {
    param($Target, $State, [string]$Path, [int]$Minutes, [DateTime]$NowUtc = [DateTime]::UtcNow)
    $decision = [pscustomobject]@{ Action = 'Wait'; Reason = ''; Changed = $false; UnsyncedMinutes = 0; DeferDownload = $false }
    $threshold = [TimeSpan]::FromMinutes([Math]::Max(1, $Minutes))
    if (-not (Test-LibraryAddressablePath $Path) -or (Test-LibraryIgnoredPath $Path)) { $decision.Action = 'Proceed'; return $decision }
    $local = Resolve-CloudLocalFilePath -Config $Target -RelativePath $Path
    $item = Get-CloudLocalFileItemIfPresent -LiteralPath $local
    if ($null -ne $item -and $item.PSIsContainer) { $decision.Action = 'Proceed'; return $decision }
    $since = Get-LibraryHandoffSince -State $State -Path $Path
    if ($null -ne $item) {
        # Files On-Demand placeholders are OneDrive working as designed; never re-download them.
        if (-not (Test-LocalContentPresent -Item $item)) { $decision.Action = 'Drop'; $decision.Reason = 'online-only file managed by OneDrive'; return $decision }
        $cloudState = Get-LibraryCloudFilesState -Path $local
        if ($cloudState -ge 0 -and ($cloudState -band 0x8)) {
            if ($null -ne $State.UnsyncedSince) { $State.UnsyncedSince.Remove($Path) }
            # OneDrive finished this file. Verifying now cannot race it; normally this only records a
            # baseline. A newer cloud version is left for OneDrive to download (the timer below
            # starts when the supervisor defers); only if OneDrive misses it is it pulled here.
            if ($null -eq $since) { $decision.Action = 'Proceed'; $decision.Reason = 'in sync'; $decision.DeferDownload = $true; return $decision }
            if (($NowUtc - $since) -lt $threshold) { $decision.Reason = 'waiting for OneDrive to download'; return $decision }
            $decision.Action = 'Proceed'; $decision.Reason = 'OneDrive did not download it'; return $decision
        }
        if ($null -ne $since) { $State.HandoffSince.Remove($Path); $decision.Changed = $true }
        # OneDrive's turn is measured from the latest of: when this supervisor first saw the file
        # unsynced, when the file was created here, and when it was last written. A copied or
        # extracted file keeps an old write time, so the write time alone handed it over at once
        # and raced OneDrive; the first sighting alone made a file edited weeks ago look stuck.
        $elapsed = $NowUtc - (Get-LibraryUnsyncedSince -State $State -Path $Path -NowUtc $NowUtc)
        foreach ($moment in @($item.LastWriteTimeUtc, $item.CreationTimeUtc)) {
            $sinceMoment = $NowUtc - $moment
            if ($sinceMoment.TotalSeconds -ge 0 -and $sinceMoment -lt $elapsed) { $elapsed = $sinceMoment }
        }
        if ($elapsed.TotalMinutes -gt 0) { $decision.UnsyncedMinutes = [int][Math]::Floor($elapsed.TotalMinutes) }
        # A conflict copy is OneDrive's own file: uploading it here races OneDrive again and makes
        # "-2", "-3" copies. It is verified only once OneDrive has synced it (above).
        if (Test-CloudConflictCopyName -RelativePath $Path) { $decision.Reason = 'OneDrive conflict copy (left to OneDrive)'; return $decision }
        if ($elapsed -lt $threshold) { $decision.Reason = 'waiting for OneDrive'; return $decision }
        if (Test-LibraryFileBusy -FullPath $local -Item $item) { $decision.Reason = 'open in an application'; return $decision }
        # OneDrive still owns the upload of this file. Uploading it here as well makes OneDrive find
        # a different cloud version later and keep both ("<name>-<COMPUTER>"). Rescue it only while
        # OneDrive reports a stall; otherwise it stays queued and is reported as stuck.
        if (-not (Test-LibraryOneDriveStall)) { $decision.Reason = 'waiting for OneDrive (not stalled)'; return $decision }
        $decision.Action = 'Proceed'; $decision.Reason = 'OneDrive stalled and did not sync it'; return $decision
    }
    # No local file (new cloud file or local deletion): OneDrive should bring it down or
    # report it. Give it the same time from the moment this supervisor first saw it.
    if ($null -eq $since) { $State.HandoffSince[$Path] = $NowUtc.ToString('o'); $decision.Changed = $true; $decision.Reason = 'waiting for OneDrive'; return $decision }
    if (($NowUtc - $since) -lt $threshold) { $decision.Reason = 'waiting for OneDrive'; return $decision }
    $decision.Action = 'Proceed'; $decision.Reason = 'OneDrive did not sync it'; return $decision
}

function Register-LibraryWatchers {
    param($Mappings,$Watchers)
    $active=@($Mappings | Where-Object Status -eq 'Discovered' | ForEach-Object Id)
    foreach($oldId in @($Watchers.Keys)){
        if($oldId -in $active){continue}
        foreach($kind in @('Changed','Created','Deleted','Renamed','Error')){Unregister-Event -SourceIdentifier ('OneDriveMultiLibrarySync.'+$oldId+'.'+$kind) -ErrorAction SilentlyContinue}
        $Watchers[$oldId].Watcher.Dispose();$Watchers.Remove($oldId) | Out-Null
    }
    foreach($mapping in @($Mappings | Where-Object Status -eq 'Discovered')){
        if($Watchers.ContainsKey($mapping.Id)){continue}
        $watcher=New-Object IO.FileSystemWatcher($mapping.SourceRoot)
        $watcher.IncludeSubdirectories=$true
        $watcher.NotifyFilter=[IO.NotifyFilters]'FileName, DirectoryName, LastWrite, Size'
        foreach($kind in @('Changed','Created','Deleted','Renamed','Error')){
            Register-ObjectEvent -InputObject $watcher -EventName $kind -SourceIdentifier ('OneDriveMultiLibrarySync.'+$mapping.Id+'.'+$kind) | Out-Null
        }
        $watcher.EnableRaisingEvents=$true
        $Watchers[$mapping.Id]=[pscustomobject]@{Watcher=$watcher;Root=$mapping.SourceRoot}
    }
}

function Write-LibrarySupervisorFault {
    param($ErrorRecord)
    try {
        New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null
        $text='{0:u} (non-fatal) {1}{2}{3}' -f [DateTime]::UtcNow,$ErrorRecord.Exception.Message,[Environment]::NewLine,$ErrorRecord.ScriptStackTrace
        [IO.File]::AppendAllText((Join-Path $DataRoot 'supervisor-error.log'),$text+[Environment]::NewLine+[Environment]::NewLine)
    } catch {}
}

function Add-LibraryFileEvents {
    param([string]$Root,$Watchers)
    # Events are grouped per library: the state is loaded and saved once per library, not once
    # per event. A busy library raises hundreds of events, and a 30,000-file state is 10 MB.
    $groups=@{}
    foreach($event in @(Get-Event | Where-Object SourceIdentifier -Like 'OneDriveMultiLibrarySync.*')){
        $id=($event.SourceIdentifier -split '\.')[1]
        if(-not $groups.ContainsKey($id)){$groups[$id]=New-Object 'System.Collections.Generic.List[object]'}
        $groups[$id].Add($event)
    }
    foreach($id in @($groups.Keys)){
        $events=$groups[$id]
        try{
            if(-not $Watchers.ContainsKey($id)){continue}
            $source=$Watchers[$id].Root
            $script:LibraryUserIgnored=Get-LibraryUserIgnored (Join-Path $Root $id)
            if($null -eq $script:LibrarySyncOptions){[void](Update-LibrarySyncOptions)}
            $stateFile=Join-Path (Join-Path $Root $id) 'state.json'
            $state=Read-CloudState -Path $stateFile
            $overflow=$false
            # Newest event first, so a just-saved file goes to the front of the queue.
            $front=New-Object 'System.Collections.Generic.List[string]'
            $seen=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
            for($index=$events.Count-1;$index -ge 0;$index--){
                $event=$events[$index]
                try{
                    if(($event.SourceIdentifier -split '\.')[2] -eq 'Error'){$state.WatcherOverflow=$true;$overflow=$true;continue}
                    $deleted=($event.SourceIdentifier -split '\.')[2] -eq 'Deleted'
                    foreach($full in @($event.SourceEventArgs.FullPath,$event.SourceEventArgs.OldFullPath)){
                        if(-not $full -or -not $full.StartsWith($source+'\',[StringComparison]::OrdinalIgnoreCase)){continue}
                        $relative=$full.Substring($source.Length).TrimStart('\')
                        if($seen.Contains($relative)){continue}
                        if(-not(Test-LibraryAddressablePath $relative) -or (Test-LibraryIgnoredPath $relative)){continue}
                        # A deleted untracked path is normally a directory event:
                        # its children are handled as files, while an empty folder
                        # has no direct Graph repair operation. Do not create an
                        # unrepairable folder item in the file queue.
                        if($deleted -and -not $state.Files.ContainsKey($relative)){continue}
                        # FileSystemWatcher reports a normal Win32 path. Resolve it
                        # before probing so a saved file below legacy MAX_PATH is
                        # handled by the same extended-path code as the scanner.
                        $localEventPath=Resolve-CloudLocalFilePath -Config ([pscustomobject]@{SourceRoot=$source}) -RelativePath $relative
                        if((Test-Path -LiteralPath $localEventPath -PathType Container) -and -not $state.Files.ContainsKey($relative)){continue}
                        [void]$seen.Add($relative); $front.Add($relative)
                    }
                }catch{Write-LibrarySupervisorFault $_}
            }
            if($front.Count){
                # A newly saved file must not wait behind an old, large baseline queue.
                $state.PendingPaths=@($front.ToArray()+@($state.PendingPaths | Where-Object {-not $seen.Contains([string]$_)}))
                $state.ReviewPaths=@($state.ReviewPaths | Where-Object {-not $seen.Contains([string]$_)})
                foreach($relative in $front){$state.ReviewReasons.Remove($relative) | Out-Null}
            }
            if($front.Count -or $overflow){Save-CloudState -State $state -Path $stateFile}
        }catch{Write-LibrarySupervisorFault $_}
        finally{
            foreach($event in $events){Remove-Event -EventIdentifier $event.EventIdentifier -ErrorAction SilentlyContinue}
            $state=$null
        }
    }
}

function Invoke-LibraryCycle {
    param($Mapping,[string]$Root,[switch]$CheckWrite)
    $folder=Join-Path $Root $Mapping.Id
    $report=[ordered]@{Id=$Mapping.Id; Name=$Mapping.Name; SourceRoot=$Mapping.SourceRoot; LibraryWebUrl=$Mapping.LibraryWebUrl;
        Status=$Mapping.Status; CheckedUtc=[DateTime]::UtcNow.ToString('o'); FilesTracked=0; Pending=0;
        ScanRemainingFolders=0; ScanFoldersVisited=0; ScanEntriesVisited=0; InitialScanComplete=$false; ReviewRequired=0; Pushed=0; Pulled=0;
        LastTransferUtc=''; LastTransferAction=''; LastTransferPath=''; PushedToday=0; PulledToday=0; WaitingForOneDrive=0; StuckFiles=@(); EndOfDaySweepDue=$false; Error='';
        Stage='';CurrentItem='';LastProgressUtc='';CycleStartedUtc=[DateTime]::UtcNow.ToString('o')}
    $script:LibraryUserIgnored=Get-LibraryUserIgnored $folder
    [void](Update-LibrarySyncOptions)
    try {
        if($Mapping.Status -ne 'Discovered'){ return [pscustomobject]$report }
        # Preserve last-known counters while the potentially large state is loading.
        $previousPath=Join-Path $folder 'status.json'
        if(Test-Path -LiteralPath $previousPath){
            # A damaged status file only loses the last-known counters shown while loading.
            $previous=$null
            try{$previous=Read-LibraryJson $previousPath}catch{}
            foreach($field in @('FilesTracked','Pending','ReviewRequired','ScanRemainingFolders','ScanFoldersVisited','ScanEntriesVisited','InitialScanComplete','LastTransferUtc','LastTransferAction','LastTransferPath')){
                if($null -ne $previous.$field){$report[$field]=$previous.$field}
            }
        }
        Publish-LibraryProgress $report $Root 'LoadingState'
        # Load the saved counters before any network call. A failed probe must
        # not erase pending/review counts or the last successful transfer in UI.
        $savedState=Read-CloudState -Path (Join-Path $folder 'state.json')
        $report.FilesTracked=$savedState.Files.Count
        $report.Pending=@($savedState.PendingPaths).Count
        $report.ReviewRequired=@($savedState.ReviewPaths).Count
        foreach($field in @('LastTransferUtc','LastTransferAction','LastTransferPath')){$report[$field]=[string]$savedState[$field]}
        if([string]$savedState.TransferDay -eq (Get-Date).ToString('yyyy-MM-dd')){
            $report.PushedToday=[int]$savedState.PushedToday; $report.PulledToday=[int]$savedState.PulledToday
        }
        Publish-LibraryProgress $report $Root 'Connecting'
        $target=Resolve-SyncLibrary $Mapping
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
        $configFile=Join-Path $folder 'config.json'
        if(Test-Path $configFile){
            $old=Read-LibraryJson $configFile
            if($old.DriveId -ne $target.DriveId -or $old.TenantId -ne $target.TenantId){throw 'Resolved target changed; previous state retained for review.'}
        }
        Save-LibraryJson $target $configFile
        $permissionFile=Join-Path $folder 'permission.json'
        Publish-LibraryProgress $report $Root 'CheckingPermission'
        Clear-LibraryPermissionProbeArtifacts -Target $target -Folder $folder | Out-Null
        if($CheckWrite){
            Save-LibraryJson (Test-LibraryWriteAccess $target $folder) $permissionFile
            $report.Status='WriteVerified'; return [pscustomobject]$report
        }
        $permission=if(Test-Path $permissionFile){Read-LibraryJson $permissionFile}else{$null}
        if(-not $permission -or $permission.DriveId -ne $target.DriveId -or $permission.Account -ne $target.Account -or $permission.TenantId -ne $target.TenantId){
            $report.Status='ReadVerified_WriteNotVerified'; return [pscustomobject]$report
        }
        # Dynamic scope isolates all existing repair/delta functions to this library's state file.
        $StatePath=Join-Path $folder 'state.json'
        $state=$savedState; $savedState=$null
        Publish-LibraryProgress $report $Root 'Reviewing'
        if((Clear-LibraryIgnoredPaths -State $state -Folder $folder) -gt 0){Save-CloudState $state}
        $reviewProgress={param($path) Publish-LibraryProgress $report $Root 'Reviewing' $path}
        if((Clear-LibraryAbandonedReviewPaths -Target $target -State $state -Folder $folder -OnProgress $reviewProgress) -gt 0){Save-CloudState $state}
        if((Update-LibraryReviewPaths -Target $target -State $state -Folder $folder -OnProgress $reviewProgress) -gt 0){Save-CloudState $state}
        Publish-LibraryProgress $report $Root 'ScanningLocal'
        # Discover local files for equality-only baseline acquisition; different copies stay conflicts.
        # Local metadata traversal is cheap; keep the cloud repair budget below at 10 paths.
        # A larger bounded batch prevents large libraries taking hours just to enumerate.
        # Keep discovering changes even with a long queue (a stalled OneDrive makes the queue
        # long exactly when discovery matters most). While the monitor reports a OneDrive
        # stall, sweep much faster so files OneDrive is not syncing are found and handed over.
        $stallBoost=Test-LibraryOneDriveStall
        $scanEntries=if($stallBoost){3000}elseif(@($state.PendingPaths).Count -lt 100){300}else{100}
        $scanInitial=if($stallBoost){6000}elseif(@($state.PendingPaths).Count -lt 100){3000}else{300}
        # A library still on its first pass with little queued work gets a longer sweep, so a big
        # mostly online-only library is mapped in hours instead of most of a day.
        $firstPassIdle=@($state.PendingPaths).Count -lt 100 -and -not (Test-LibraryInitialScanComplete -Folder $folder)
        # Files waiting for review are not queued again by the scan (a set: one lookup per path).
        $reviewSet=New-LibraryPathSet $state.ReviewPaths
        $scanSeconds=if($stallBoost){30}elseif($firstPassIdle){25}else{8}
        if($firstPassIdle -and -not $stallBoost){$scanInitial=10000}
        if($script:LibraryScanAsync){
            # Collect what the last background scan of this library found, then start the next
            # one; it runs while this cycle transfers and the other libraries are processed.
            $paths=@(Receive-LibraryBackgroundScan -Folder $folder | Where-Object {-not $reviewSet.Contains([string]$_)})
            Start-LibraryBackgroundScan -Target $target -Folder $folder -State $state -Seconds $(if($stallBoost){60}else{120})
        }
        else{
            $paths=@(Get-LibraryLocalChangedPaths -Target $target -Folder $folder -State $state -MaxEntries $scanEntries -MaxInitialEntries $scanInitial -MaxSeconds $scanSeconds | Where-Object {-not $reviewSet.Contains([string]$_)})
        }
        $reviewSet=$null
        # The delta check updates and saves this same state object, so no reload is needed.
        Publish-LibraryProgress $report $Root 'ReadingCloudChanges'
        $paths+=@(Get-CloudRemoteChangedPaths -Config $target -MaxPages 1 -State $state)
        Publish-LibraryProgress $report $Root 'PreparingQueue'
        # Merge queue and new finds in order without duplicates. A first pass over a big library
        # can queue tens of thousands of files, so use a set, not Select-Object -Unique.
        $merged=New-Object 'System.Collections.Generic.List[string]'
        $mergedSeen=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        # Untracked paths in the queue are capped: the folder scan finds them again later, while
        # tracked paths (including cloud changes from the delta feed) are always kept.
        $untrackedRoom=5000
        foreach($candidate in @($state.PendingPaths)+$paths){
            $candidate=[string]$candidate
            # Same rule as Test-LibraryAddressablePath, inline: a function call per path is slow here.
            if([string]::IsNullOrWhiteSpace($candidate) -or $mergedSeen.Contains($candidate)){continue}
            if(-not $state.Files.ContainsKey($candidate)){if($untrackedRoom -le 0){continue}; $untrackedRoom--}
            [void]$mergedSeen.Add($candidate); $merged.Add($candidate)
        }
        $paths=$merged.ToArray(); $merged=$null; $mergedSeen=$null
        $state.PendingPaths=$paths
        # Choose the files that are ready: OneDrive finished them, or OneDrive had its turn and
        # missed them. Drawings and native files are looked at first; end-of-day files (.bak,
        # autosaves, Plant 3D databases) wait for the evening sweep. Files still waiting keep
        # their place, so a long queue cannot hide one that is ready.
        $options=Update-LibrarySyncOptions
        $handoffMinutes=[int]$options.HandoffMinutes
        $endOfDayOpen=Test-LibraryEndOfDaySweepDue -State $state -Hour ([int]$options.EndOfDayHour)
        # Hash comparison makes a verify-only file cost well under a second, so allow plenty per
        # cycle; the 90-second transfer budget still bounds the time one library can take.
        $readyLimit=100*[int]$options.TransferThreads
        $ready=New-Object 'System.Collections.Generic.List[string]'
        $stuck=New-Object 'System.Collections.Generic.List[object]'
        $waiting=0; $examined=0; $endOfDayReady=0
        $deferDownload=@{}
        # One classification pass: end-of-day files apart, the rest in queue order with
        # drawings and native files first (same order as Get-LibraryQueueOrder).
        $dropped=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        $endOfDayPaths=New-Object 'System.Collections.Generic.List[string]'
        $priorityPaths=New-Object 'System.Collections.Generic.List[string]'
        $normalPaths=New-Object 'System.Collections.Generic.List[string]'
        $excludedPaths=New-Object 'System.Collections.Generic.List[string]'
        foreach($candidate in $paths){
            switch(Get-LibraryFileClass -Path $candidate -Options $options){
                'EndOfDay'{$endOfDayPaths.Add($candidate)}
                'Priority'{$priorityPaths.Add($candidate)}
                'Excluded'{$excludedPaths.Add($candidate)}
                default{$normalPaths.Add($candidate)}
            }
        }
        $priorityCount=$priorityPaths.Count
        $priorityPaths.AddRange($normalPaths); $priorityPaths.AddRange($excludedPaths)
        $otherPaths=$priorityPaths; $normalPaths=$null; $excludedPaths=$null
        $evaluate={
            param([string]$Candidate,[bool]$EndOfDay)
            if(([DateTime]::UtcNow-[DateTime]::Parse($report.LastProgressUtc).ToUniversalTime()).TotalSeconds -ge 5){Publish-LibraryProgress $report $Root 'PreparingQueue' $Candidate}
            $decision=Get-LibraryHandoffDecision -Target $target -State $state -Path $Candidate -Minutes $handoffMinutes
            if($decision.UnsyncedMinutes -ge $handoffMinutes -and -not $EndOfDay){
                $stuck.Add([pscustomobject]@{Path=$Candidate;MinutesUnsynced=[int]$decision.UnsyncedMinutes;Reason=(Get-LibraryStuckReason -Target $target -Path $Candidate -Decision $decision)})
            }
            if($decision.Action -eq 'Proceed'){
                if($ready.Count -lt $readyLimit){$ready.Add($Candidate); $deferDownload[$Candidate]=[bool]$decision.DeferDownload}
                return 'Proceed'
            }
            # Collected and removed in one pass below: rebuilding a long queue per dropped file
            # made hundreds of large temporary arrays each cycle.
            if($decision.Action -eq 'Drop'){[void]$dropped.Add($Candidate); return 'Drop'}
            return 'Wait'
        }
        if($endOfDayOpen){
            # Evening pass: look at every end-of-day file (they are few), using up to half the
            # slots so drawings keep moving too. The pass is done when none is ready any more;
            # files still open wait for the next evening, never for working hours.
            $endOfDaySlots=[Math]::Max(1,[int]($readyLimit/2))
            foreach($candidate in $endOfDayPaths){
                if($ready.Count -ge $endOfDaySlots){$endOfDayReady++; continue}
                $outcome=& $evaluate $candidate $true
                if($outcome -eq 'Proceed'){$endOfDayReady++}elseif($outcome -eq 'Wait'){$waiting++}
            }
            if($endOfDayReady -eq 0){$state.LastEveningSweepUtc=[DateTime]::UtcNow.ToString('o')}
        }
        else{$waiting+=$endOfDayPaths.Count}
        # Drawings and native files first, then everything else in arrival order. At most 2000
        # per cycle; past that the queue is visited from a rotating start, so files behind a
        # long run of waiting files are still examined (see Get-LibraryExamineOrder).
        foreach($candidate in (Get-LibraryExamineOrder -Paths $otherPaths -PriorityCount $priorityCount -Budget 2000 -Folder $folder)){
            $examined++
            if((& $evaluate ([string]$candidate) $false) -eq 'Wait'){$waiting++}
        }
        if($dropped.Count){$state.PendingPaths=@(@($state.PendingPaths) | Where-Object {-not $dropped.Contains([string]$_)})}
        $dropped=$null
        $pendingSet=New-Object 'System.Collections.Generic.HashSet[string]' ([string[]]@($state.PendingPaths),[StringComparer]::OrdinalIgnoreCase)
        foreach($stale in @($state.HandoffSince.Keys | Where-Object {-not $pendingSet.Contains([string]$_)})){$state.HandoffSince.Remove($stale)}
        if($null -ne $state.UnsyncedSince){foreach($stale in @($state.UnsyncedSince.Keys | Where-Object {-not $pendingSet.Contains([string]$_)})){$state.UnsyncedSince.Remove($stale)}}
        $pendingSet=$null
        $report.WaitingForOneDrive=$waiting
        $report.StuckFiles=@($stuck | Sort-Object MinutesUnsynced -Descending | Select-Object -First 5)
        $report.EndOfDaySweepDue=[bool]$endOfDayOpen
        $errors=New-Object 'System.Collections.Generic.List[string]'
        # Paths whose local file is gone need one cloud lookup before any transfer; do those
        # here, then hand the rest to the parallel transfer workers.
        $work=New-Object 'System.Collections.Generic.List[object]'
        # Paths leaving the queue here are collected and filtered out once below.
        $leaving=New-LibraryPathSet
        foreach($path in @($ready)){
            if(([DateTime]::UtcNow-[DateTime]::Parse($report.LastProgressUtc).ToUniversalTime()).TotalSeconds -ge 5){Publish-LibraryProgress $report $Root 'PreparingQueue' $path}
            if(-not(Test-LibraryAddressablePath $path) -or (Test-LibraryIgnoredPath $path)){[void]$leaving.Add($path);continue}
            try{if(Clear-LibraryGonePath -Target $target -State $state -Path $path -PendingRemovals $leaving){continue}}
            catch{$errors.Add("$path`: $($_.Exception.Message)");continue}
            # A file open in CAD, Office or Plant 3D is still changing; comparing it now would
            # report a false conflict. It stays queued until the application closes it.
            try{
                $localFull=Resolve-CloudLocalFilePath -Config $target -RelativePath $path
                $localItem=Get-CloudLocalFileItemIfPresent -LiteralPath $localFull
                if($null -ne $localItem -and -not $localItem.PSIsContainer -and (Test-LocalContentPresent -Item $localItem) -and (Test-LibraryFileBusy -FullPath $localFull -Item $localItem)){$report.WaitingForOneDrive++;continue}
            }catch{}
            $known=if($state.Files.ContainsKey($path)){$state.Files[$path]}else{$null}
            $work.Add([pscustomobject]@{Path=$path;KnownEntry=$known;DeferDownload=[bool]$deferDownload[$path]})
        }
        if($leaving.Count){$state.PendingPaths=Remove-LibraryListPaths $state.PendingPaths $leaving}
        $leaving=$null
        Save-CloudState $state
        Publish-LibraryProgress $report $Root 'Transferring'
        $results=Invoke-LibraryTransfers -Target $target -Work $work.ToArray() -Threads ([int]$options.TransferThreads) -BudgetSeconds 90
        Publish-LibraryProgress $report $Root 'SavingState'
        # Apply every worker result to a fresh copy of the state and save once.
        $work=$null; $state=$null
        $state=Read-CloudState
        # Finished and failed paths leave the queue in one pass after the loop; a failure that
        # is not a conflict goes to the back so one bad file cannot starve the queue.
        $finished=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        $requeue=New-Object 'System.Collections.Generic.List[string]'
        # Review list changes are also collected and applied once after the loop.
        $reviewSet=New-LibraryPathSet $state.ReviewPaths
        $reviewLeaving=New-LibraryPathSet
        $reviewJoining=New-Object 'System.Collections.Generic.List[string]'
        foreach($r in @($results | Where-Object {$null -ne $_})){
            $path=[string]$r.Path
            if($r.PSObject.Properties['FileTracked']){
                if($r.FileTracked -and $null -ne $r.FileEntry){$state.Files[$path]=$r.FileEntry}
                elseif(-not $r.FileTracked){$state.Files.Remove($path) | Out-Null}
            }
            if(-not $r.Failed -and $r.Deferred -gt 0){
                # OneDrive owes this download. Keep the file queued and start its timer; if
                # OneDrive still has not brought it down after the wait, it is pulled here.
                if(-not $state.HandoffSince.ContainsKey($path)){$state.HandoffSince[$path]=[DateTime]::UtcNow.ToString('o')}
                continue
            }
            $report.Pushed+=$r.Pushed; $report.Pulled+=$r.Pulled
            if(-not $r.Failed){
                [void]$finished.Add($path)
                $state.HandoffSince.Remove($path) | Out-Null
                if($reviewSet.Remove($path)){
                    if(-not $reviewJoining.Remove($path)){[void]$reviewLeaving.Add($path)}
                    $state.ReviewReasons.Remove($path) | Out-Null
                }
                if($r.Pushed -gt 0 -or $r.Pulled -gt 0){
                    $state.LastTransferUtc=[DateTime]::UtcNow.ToString('o')
                    $state.LastTransferAction=if($r.Pushed -gt 0){'Pushed'}else{'Pulled'}
                    $state.LastTransferPath=$path
                    $today=(Get-Date).ToString('yyyy-MM-dd')
                    if([string]$state.TransferDay -ne $today){$state.TransferDay=$today;$state.PushedToday=0;$state.PulledToday=0}
                    $state.PushedToday=[int]$state.PushedToday+[int]$r.Pushed
                    $state.PulledToday=[int]$state.PulledToday+[int]$r.Pulled
                }
                continue
            }
            $reviewError=''
            foreach($e in @($r.Errors)){$errors.Add([string]$e); if(Test-LibraryReviewRequired ([string]$e)){$reviewError=[string]$e}}
            [void]$finished.Add($path)
            if($reviewError){
                # Already listed: keeps its place. Listed and leaving earlier in this loop: stays.
                if($reviewSet.Add($path)){if(-not $reviewLeaving.Remove($path)){$reviewJoining.Add($path)}}
                $state.ReviewReasons[$path]=$reviewError
            }
            else{$requeue.Add($path)}
        }
        if($reviewLeaving.Count -or $reviewJoining.Count){$state.ReviewPaths=Add-LibraryListPaths (Remove-LibraryListPaths $state.ReviewPaths $reviewLeaving) $reviewJoining.ToArray()}
        $reviewSet=$null; $reviewLeaving=$null; $reviewJoining=$null
        if($finished.Count){$state.PendingPaths=@(@(@($state.PendingPaths) | Where-Object {-not $finished.Contains([string]$_)})+$requeue.ToArray())}
        $finished=$null; $requeue=$null; $results=$null
        $state.LastCycleUtc=[DateTime]::UtcNow.ToString('o'); $state.LastFailure=($errors -join '; ')
        if(-not $errors.Count){$state.LastSuccessfulCycleUtc=$state.LastCycleUtc}
        Save-CloudState $state
        $report.FilesTracked=$state.Files.Count; $report.Pending=@($state.PendingPaths).Count; $report.ReviewRequired=@($state.ReviewPaths).Count
        if([string]$state.TransferDay -eq (Get-Date).ToString('yyyy-MM-dd')){$report.PushedToday=[int]$state.PushedToday;$report.PulledToday=[int]$state.PulledToday}
        $report.LastTransferUtc=[string]$state.LastTransferUtc; $report.LastTransferAction=[string]$state.LastTransferAction; $report.LastTransferPath=[string]$state.LastTransferPath
        $scanFile=Join-Path $folder 'scan.json'
        if(Test-Path -LiteralPath $scanFile -PathType Leaf){
            # Display counters only: a damaged scan file (the scanner recovers it) must not
            # block the cycle after its transfers were saved.
            $scan=$null
            try{$scan=Read-LibraryJson $scanFile}catch{}
            if($null -ne $scan){
                $report.InitialScanComplete=[bool]$scan.InitialCompleted
                $report.ScanFoldersVisited=[long]$scan.InitialFoldersVisited
                $report.ScanEntriesVisited=[long]$scan.InitialEntriesVisited
                $report.ScanRemainingFolders=if($report.InitialScanComplete){0}else{@($scan.Queue).Count}
            }
        }
        $report.Error=if($state.LastFailure){$state.LastFailure}elseif($report.ReviewRequired){[string]$state.ReviewReasons[[string]$state.ReviewPaths[0]]}else{''}
        $report.Status=Get-LibraryWorkStatus -ErrorCount $errors.Count -Pending $report.Pending `
            -Tracked $report.FilesTracked -ScanRemainingFolders $report.ScanRemainingFolders -ReviewCount $report.ReviewRequired
    } catch {
        $report.Status='Blocked'; $report.Error=$_.Exception.Message
        # Keep the stack trace next to this library's state. The dashboard only
        # shows a safe one-line message, while this file makes a background
        # failure diagnosable without guessing or exposing it in alerts.
        try {
            $detailPath=Join-Path $folder 'library-error.log'
            $detail='{0:u} {1}{2}{3}' -f [DateTime]::UtcNow,$_.Exception.Message,[Environment]::NewLine,$_.ScriptStackTrace
            [IO.File]::AppendAllText($detailPath,$detail+[Environment]::NewLine+[Environment]::NewLine)
        } catch {}
    }
    finally {
        $report.CheckedUtc=[DateTime]::UtcNow.ToString('o')
        if($report.Status -ne 'Blocked'){$report.Stage='';$report.CurrentItem=''}
        Publish-LibraryReport $report $Root
    }
    return [pscustomobject]$report
}

if($LoadFunctionsOnly){return}
if($VerifyWrite -and -not $LibraryId){throw 'Specify -LibraryId when verifying write access; only that library receives a test file.'}
if($Authenticate){
    if($Enable -or $Disable -or $DiscoverOnly){throw '-Authenticate is only valid with a foreground check.'}
    $available=@(Get-SyncMappings | Where-Object Status -eq 'Discovered')
    if(-not $available.Count){throw 'No verified local mapping is available for Graph sign-in.'}
    $accounts=@($available.Account | Select-Object -Unique)
    $tenants=@($available.TenantId | Select-Object -Unique)
    if($accounts.Count -ne 1 -or $tenants.Count -ne 1){throw 'Multiple Graph accounts or tenants need separate interactive sessions.'}
    # Use the same bundled Graph runtime as the background supervisor.
    $runtimePointer=Join-Path $PSScriptRoot 'graph-runtime.json'
    if(Test-Path -LiteralPath $runtimePointer -PathType Leaf){Import-Module ([string](Read-LibraryJson $runtimePointer).ManifestPath) -ErrorAction Stop}
    else{Import-Module Microsoft.Graph.Authentication -ErrorAction Stop}
    Connect-MgGraph -TenantId $tenants[0] -Scopes 'Files.ReadWrite.All','Sites.Read.All','Files.ReadWrite' -UseDeviceAuthentication -ContextScope CurrentUser -NoWelcome -ErrorAction Stop
    $signedIn=[string](Get-MgContext).Account
    if($signedIn -ine $accounts[0]){
        # Connect-MgGraph silently reuses a cached token, so a wrong account would be picked
        # again on every retry. Sign it out now so the next run shows a fresh device code.
        try{Disconnect-MgGraph -ErrorAction Stop | Out-Null}catch{}
        throw ("Signed-in Graph account '$signedIn' differs from the mapped Windows OneDrive account '"+$accounts[0]+"'. It was signed out; run again and sign in as "+$accounts[0]+'.')
    }
    # Background sync signs in silently, and the Graph SDK only does that when its
    # authentication record (~\.mg\mg.authrecord.json) names a cached account. A device-code
    # sign-in after Disconnect-MgGraph can leave the token cache without that record, so
    # write it explicitly from the account that just signed in.
    $context=Get-MgContext
    $me=Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/me?$select=id' -ErrorAction Stop
    $recordFolder=Join-Path ([Environment]::GetFolderPath('UserProfile')) '.mg'
    New-Item -ItemType Directory -Path $recordFolder -Force | Out-Null
    $record=[ordered]@{username=$signedIn;authority='login.microsoftonline.com';homeAccountId=([string]$me.id+'.'+[string]$context.TenantId);
        tenantId=[string]$context.TenantId;clientId=[string]$context.ClientId;version='1.0'}
    [IO.File]::WriteAllText((Join-Path $recordFolder 'mg.authrecord.json'),($record | ConvertTo-Json -Compress),(New-Object Text.UTF8Encoding($false)))
    # Prove a separate process can reuse the sign-in, exactly as the background supervisor does.
    $manifest=(Get-Module Microsoft.Graph.Authentication | Select-Object -First 1).Path
    $probe=Start-Job -ScriptBlock {
        param($m,$tenant)
        Import-Module $m -ErrorAction Stop
        Connect-MgGraph -TenantId $tenant -Scopes 'Files.ReadWrite.All','Sites.Read.All' -UseDeviceAuthentication -ContextScope CurrentUser -NoWelcome -ClientTimeout 15 -ErrorAction Stop | Out-Null
        (Get-MgContext).Account
    } -ArgumentList @($manifest,[string]$context.TenantId)
    try{
        if(-not(Wait-Job $probe -Timeout 25)){throw 'Background reuse of the sign-in timed out.'}
        $probeAccount=Receive-Job $probe -ErrorAction Stop
        if([string]$probeAccount -ine $signedIn){throw "Background reuse returned '$probeAccount'."}
        Write-Host ('Signed in as '+$signedIn+'; background sync can reuse this sign-in.')
    } finally {Remove-Job $probe -Force -ErrorAction SilentlyContinue}
    $Once=$true
}
$runKey='HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$stop=Join-Path $DataRoot 'supervisor.stop'
if($Disable){New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null; Set-Content -LiteralPath $stop -Value 'disabled'; Remove-ItemProperty $runKey -Name OneDriveMultiLibrarySync -ErrorAction SilentlyContinue; return}
if($DiscoverOnly){Get-SyncMappings; return}
if($Enable){
    New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null
    Remove-Item -LiteralPath $stop -ErrorAction SilentlyContinue
    $command='-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "'+$PSCommandPath+'" -DataRoot "'+$DataRoot+'"'
    $exe=Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Set-ItemProperty $runKey -Name OneDriveMultiLibrarySync -Value ('"'+$exe+'" '+$command)
    Start-Process $exe -ArgumentList $command -WindowStyle Hidden
    return
}
$mutex=New-Object Threading.Mutex($false,('Local\OneDriveMultiLibrarySync-'+[Security.Principal.WindowsIdentity]::GetCurrent().User.Value))
$mutexHeld=$false
try{$mutexHeld=$mutex.WaitOne(0)}catch [Threading.AbandonedMutexException]{$mutexHeld=$true}
if(-not $mutexHeld){
    $mutex.Dispose()
    # Sign-in alone is complete at this point; the running supervisor uses the cached token.
    if($Authenticate -and -not $VerifyWrite){Write-Host 'Graph sign-in saved. The running sync supervisor will use it on its next cycle.'; return}
    throw 'Multi-library supervisor is already running. Stop it before manual verification.'
}
$watchers=@{}
# Continuous mode scans in the background; one-shot checks stay synchronous and repeatable.
$script:LibraryScanAsync=(-not $Once -and -not $VerifyWrite)
try{
    # Check the stop request before the first cycle too: a supervisor started while a manual
    # action holds sync paused must not run a cycle and save a stale state over that action.
    # A one-shot check (-Once, -VerifyWrite) is that manual action, so it always runs once.
    while($Once -or $VerifyWrite -or -not(Test-Path -LiteralPath $stop)){
        $mappings=@(Get-SyncMappings)
        if($LibraryId -and $LibraryId -notin @($mappings.Id)){throw 'Requested library is not currently mapped.'}
        if($VerifyWrite){$mappings=@($mappings | Where-Object Id -eq $LibraryId)}
        if(-not $Once -and -not $VerifyWrite){
            # Event ingestion can itself read/write a large state file. Publish
            # before it, not only after entering Invoke-LibraryCycle.
            foreach($mapping in @($mappings | Where-Object Status -eq 'Discovered')){
                $eventReport=[ordered]@{Id=$mapping.Id;Name=$mapping.Name;SourceRoot=$mapping.SourceRoot;LibraryWebUrl=$mapping.LibraryWebUrl;Error=''}
                $eventStatus=Join-Path (Join-Path $DataRoot $mapping.Id) 'status.json'
                if(Test-Path -LiteralPath $eventStatus){
                    # A damaged status file is treated as absent; it must not stop the supervisor.
                    $eventPrevious=$null
                    try{$eventPrevious=Read-LibraryJson $eventStatus}catch{}
                    if($null -ne $eventPrevious){foreach($property in $eventPrevious.PSObject.Properties){$eventReport[$property.Name]=$property.Value}}
                }
                $eventReport.Error=''
                Publish-LibraryProgress $eventReport $DataRoot 'ReadingEvents'
            }
            # A watcher or event fault must not stop sync for every library.
            try{Register-LibraryWatchers -Mappings $mappings -Watchers $watchers}catch{Write-LibrarySupervisorFault $_}
            try{Add-LibraryFileEvents -Root $DataRoot -Watchers $watchers}catch{Write-LibrarySupervisorFault $_}
        }
        $priorStatus=Join-Path $DataRoot 'status.json'
        $priorLibraries=@()
        if(-not $VerifyWrite -and (Test-Path -LiteralPath $priorStatus)){
            try{$priorLibraries=@((Read-LibraryJson $priorStatus -MaxBytes $script:LibrarySummaryMaxBytes).Libraries)}catch{$priorLibraries=@()}
        }
        $missing=@(Select-LibraryMissingReports -Prior $priorLibraries -Mappings $mappings)
        $reports=@()
        foreach($mapping in $mappings){
            $reports+=@(Invoke-LibraryCycle -Mapping $mapping -Root $DataRoot -CheckWrite:($VerifyWrite -and $mapping.Id -eq $LibraryId))
            if(-not $VerifyWrite){
                # Publish after every library so a long cycle on one library does not
                # make the others look stale. Unprocessed libraries keep their last report.
                $done=@($reports.Id)
                $waiting=@($priorLibraries | Where-Object {$_ -and $_.Id -in @($mappings.Id) -and $_.Id -notin $done})
                Save-LibraryJson ([pscustomobject]@{CheckedUtc=[DateTime]::UtcNow.ToString('o'); Libraries=@($reports)+$waiting+$missing}) $priorStatus
            }
        }
        $reports+=$missing
        if(-not $VerifyWrite){Save-LibraryJson ([pscustomobject]@{CheckedUtc=[DateTime]::UtcNow.ToString('o'); Libraries=$reports}) $priorStatus}
        if($Once -or $VerifyWrite){$reports; break}
        Clear-LibraryMemory
        $cyclePause=if(@($reports | Where-Object {$_.Status -in @('Scanning','Pending','Retrying','NeedsReview')}).Count -gt 0){15}else{30}
        for($i=0;$i -lt $cyclePause -and -not(Test-Path -LiteralPath $stop);$i++){Start-Sleep -Seconds 1}
    }
} catch {
    # A hidden background PowerShell window otherwise loses its terminating
    # exception. Persist a compact fault record so the monitor can report the
    # real cause instead of only restarting a missing supervisor.
    try {
        New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null
        $faultPath=Join-Path $DataRoot 'supervisor-error.log'
        $faultText='{0:u} {1}{2}{3}' -f [DateTime]::UtcNow,$_.Exception.Message,[Environment]::NewLine,$_.ScriptStackTrace
        [IO.File]::AppendAllText($faultPath,$faultText+[Environment]::NewLine+[Environment]::NewLine)
    } catch {}
    throw
} finally{
    foreach($id in @($watchers.Keys)){
        foreach($eventName in @('Changed','Created','Deleted','Renamed','Error')){Unregister-Event -SourceIdentifier ('OneDriveMultiLibrarySync.'+$id+'.'+$eventName) -ErrorAction SilentlyContinue}
        $watchers[$id].Watcher.Dispose()
    }
    foreach($pool in @($script:LibraryScanPool,$script:LibraryTransferPool)){if($pool){try{$pool.Dispose()}catch{}}}
    try{$mutex.ReleaseMutex()}catch{}
    $mutex.Dispose()
}
