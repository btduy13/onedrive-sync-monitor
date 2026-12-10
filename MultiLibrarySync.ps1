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
        $tenantIds = @(Add-LibraryListPaths @() @($owners | ForEach-Object { ConvertTo-CompanyBackupTenant $_.TenantId }))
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
    param($Value,[string]$Path,[switch]$Stream)
    # -Stream writes a top-level list as a JSON array (ConvertTo-Json in Windows PowerShell 5.1
    # turns a piped array into {"value":[...],"Count":n}) and never builds the text in memory.
    Write-CloudJsonFile -Value $Value -Path $Path -Depth 12 -Stream:$Stream
}

function Get-LibraryUtcNow {
    # Every time rule (hand-off timers, forced-sync schedule, deadline) reads the clock here,
    # so a test can move time without waiting.
    return [DateTime]::UtcNow
}

function ConvertTo-LibraryUtc {
    param($Value)
    # A DateTime or an ISO-8601 text as UTC; $null when it is neither. A time without a zone is UTC.
    $parsed=[DateTime]::MinValue
    if($Value -is [DateTime]){$parsed=$Value}
    elseif(-not $Value -or -not [DateTime]::TryParse([string]$Value,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::RoundtripKind,[ref]$parsed)){return $null}
    if($parsed.Kind -eq [DateTimeKind]::Unspecified){return [DateTime]::SpecifyKind($parsed,[DateTimeKind]::Utc)}
    return $parsed.ToUniversalTime()
}

# Error logs rotate at this size to <name>.1, so a fault repeated every cycle cannot fill the disk.
$script:LibraryLogMaxBytes=5MB

function Add-LibraryLogEntry {
    param([string]$Path,[string]$Text)
    # Each entry starts with its {0:u} UTC time; the monitor quotes the last entry in its alerts.
    try{
        New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force | Out-Null
        $info=New-Object IO.FileInfo $Path
        if($info.Exists -and $info.Length -ge $script:LibraryLogMaxBytes){
            $older=$Path+'.1'
            if([IO.File]::Exists($older)){[IO.File]::Delete($older)}
            [IO.File]::Move($Path,$older)
        }
        [IO.File]::AppendAllText($Path,$Text+[Environment]::NewLine+[Environment]::NewLine)
    }catch{}
}

# Set while a forced sync runs; passing it stops the run like the stop file does.
$script:ForcedSyncDeadlineUtc=$null

function Get-LibraryStopReason {
    # Why sync must stop now, or '' to go on. Checked before each transfer, after each cloud
    # change page, every 1,000 hand-off decisions and scanned files, and between forced stages,
    # so a pause or the deadline ends the work within about a minute.
    #   Paused      supervisor.stop says operator (or is empty or unreadable): the operator's pause
    #   Interactive supervisor.stop says interactive: the dashboard paused sync for a manual action
    #   Deadline    the forced sync's deadline passed
    $stopFile=Join-Path $DataRoot 'supervisor.stop'
    if([IO.File]::Exists($stopFile)){
        $text=''
        try{$text=[IO.File]::ReadAllText($stopFile)}catch{}
        if($text.TrimStart().StartsWith('interactive',[StringComparison]::OrdinalIgnoreCase)){return 'Interactive'}
        return 'Paused'
    }
    if($null -ne $script:ForcedSyncDeadlineUtc -and (Get-LibraryUtcNow) -ge $script:ForcedSyncDeadlineUtc){return 'Deadline'}
    return ''
}

function Test-LibraryStopRequested { return [bool](Get-LibraryStopReason) }

function Write-LibraryOperatorPause {
    param([string]$Root)
    # The operator's pause, also over a dashboard's temporary "interactive" pause: the operator's
    # intent wins. The dashboard writes its own "interactive <pid> <utc>" after calling -Disable.
    New-Item -ItemType Directory -Path $Root -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path $Root 'supervisor.stop'),'operator '+[DateTime]::UtcNow.ToString('o'))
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
    # The engine's own pull work files (.partial.tmp, .prepull-backup): never a user file.
    return ($leaf.StartsWith('.onedrive-sync-monitor-',[StringComparison]::OrdinalIgnoreCase) -or $leaf -ieq 'desktop.ini' -or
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
        'exceeds Microsoft''s 400-character SharePoint/OneDrive',
        'Local name has a character OneDrive cannot store'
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
            if($null -eq $item -or $item.PSIsContainer){continue}
            if(-not(Test-LocalContentPresent -Item $item)){
                # Back as an online-only placeholder: OneDrive shows the cloud copy there. When that
                # copy is still the verified baseline (same eTag), nothing differs: it leaves review.
                # The placeholder is never opened; its baseline entry is kept.
                $known=$State.Files[$path]
                if($null -eq $known -or -not [string]$known.ETag){continue}
                $remote=Get-RemoteItem -DriveId $Target.DriveId -RelativePath $path
                if($null -eq $remote -or $null -eq $remote.file -or [string]$remote.eTag -cne [string]$known.ETag){continue}
                [void]$cleared.Add($path)
                $State.ReviewReasons.Remove($path) | Out-Null
                Write-CloudLog "REVIEW-CLEARED $path (online-only placeholder; the cloud copy is the verified baseline)"
                $resolved++
                continue
            }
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
    # that structural event as a file leads to a permanent "Cloud path is a
    # folder" retry. Leave folder synchronization to OneDrive and discard only
    # this non-file work item.
    if($remote -and -not $remote.folder){return $false}
    $State.Files.Remove($Path) | Out-Null
    if($null -ne $PendingRemovals){[void]$PendingRemovals.Add($Path)}
    else{$State.PendingPaths=Remove-LibraryListPaths $State.PendingPaths (New-LibraryPathSet @($Path))}
    if(@($State.ReviewPaths) -contains $Path){$State.ReviewPaths=Remove-LibraryListPaths $State.ReviewPaths (New-LibraryPathSet @($Path))}
    $State.ReviewReasons.Remove($Path) | Out-Null
    return $true
}

function Get-LibraryIgnoreFingerprint {
    $text=(@(if($script:LibraryUserIgnored){$script:LibraryUserIgnored | Sort-Object}) -join '|')+'#'+(@(if($script:LibrarySyncOptions){$script:LibrarySyncOptions.ExcludedPatterns}) -join '|')
    $sha=[Security.Cryptography.SHA256]::Create()
    try{return ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text)))).Replace('-','')}
    finally{$sha.Dispose()}
}

function Clear-LibraryIgnoredPaths {
    param($State,[string]$Folder='')
    # Checking every tracked file costs minutes on a large library (156 s at 451,000 paths), and
    # tracked files only become ignored when the ignore list or excluded patterns change. Check
    # them all when the fingerprint differs from the one saved in the library folder (first run,
    # or the lists changed); otherwise check only the queued and review paths. The fingerprint
    # is kept in a file, not in the process, so a restart does not check everything again.
    $saved=''
    if($Folder){try{$saved=[string](Read-LibraryJson (Join-Path $Folder 'ignore-fingerprint.json')).Fingerprint}catch{}}
    $candidates=if(-not $Folder -or $saved -cne (Get-LibraryIgnoreFingerprint)){@($State.Files.Keys)+@($State.PendingPaths)+@($State.ReviewPaths)}else{@($State.PendingPaths)+@($State.ReviewPaths)}
    $ignoredPaths=@($candidates | Where-Object {Test-LibraryIgnoredPath ([string]$_)})
    $ignored=New-LibraryPathSet $ignoredPaths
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

function Save-LibraryIgnoreFingerprint {
    param([string]$Folder)
    # Called after the state without the newly ignored paths is saved: a crash in between
    # makes the next start check every path again instead of missing one.
    $path=Join-Path $Folder 'ignore-fingerprint.json'
    $fingerprint=Get-LibraryIgnoreFingerprint
    try{if([string](Read-LibraryJson $path).Fingerprint -ceq $fingerprint){return}}catch{}
    Save-LibraryJson ([pscustomobject]@{Fingerprint=$fingerprint}) $path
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
        # Folders that could not be listed in this pass (the first five named) and in the last
        # whole pass (see Get-LibraryLocalChangedPaths).
        UnreadableFolders = 0
        UnreadablePaths = @()
        LastPassUnreadableFolders = 0
    }
}

function Move-LibraryScanRecovery {
    param([Parameter(Mandatory = $true)][string]$ScanFile)
    $stamp = [DateTime]::UtcNow.ToString('yyyyMMdd-HHmmssfff')
    $recovery = $ScanFile + '.recovery-' + $stamp + '-' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.json'
    Move-Item -LiteralPath $ScanFile -Destination $recovery -Force -ErrorAction Stop
    return $recovery
}

function Remove-LibraryOldScanRecovery {
    param([string]$Folder, [int]$Days = 7)
    # A recovered scan cursor is kept for diagnosis for a week, then deleted: each one can be as
    # large as scan.json, and nothing else removes them. Age from the name's stamp, or the file.
    $removed = 0
    try {
        if (-not [IO.Directory]::Exists($Folder)) { return 0 }
        $limit = (Get-LibraryUtcNow).AddDays(-$Days)
        foreach ($file in [IO.Directory]::GetFiles($Folder, 'scan.json.recovery-*')) {
            try {
                $stamp = [DateTime]::MinValue
                $name = [IO.Path]::GetFileName($file)
                $made = if ($name -match '^scan\.json\.recovery-(\d{8}-\d{9})-' -and [DateTime]::TryParseExact($Matches[1], 'yyyyMMdd-HHmmssfff', [Globalization.CultureInfo]::InvariantCulture, ([Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal), [ref]$stamp)) { $stamp } else { [IO.File]::GetLastWriteTimeUtc($file) }
                if ($made -lt $limit) { [IO.File]::Delete($file); $removed++ }
            } catch { }
        }
    } catch { }
    return $removed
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
    param($Target,$Files,$Scan,[int]$MaxEntries=100,[int]$MaxSeconds=8,[int]$MaxInitialEntries=0,
        [int]$KnownBudget=1000,[int]$KnownSeconds=0,[int]$BaselineBudget=1000)
    # One slice of the metadata-only sweep: part of the folder tree, then part of the tracked
    # files. Scan is the cursor (Read-LibraryScanState). It is advanced here and returned; the
    # caller saves it only after the found paths are in the saved state, so a stop in between
    # scans those entries again instead of losing what was found. Files is the tracked map and
    # is only read; a background scan gets its own copy. KnownBudget -1 checks every tracked
    # file; KnownSeconds > 0 bounds that check in time. Returns the found paths and how far
    # the tree pass and the tracked check got. A folder that cannot be listed is skipped but
    # counted (UnreadableFolders): the tree is not complete (TreeComplete) while one could not be
    # read, even when the pass got through the whole queue (PassDone).
    $scan=$Scan
    # A cursor saved by an older version has no unreadable-folder counters yet.
    foreach($field in 'UnreadableFolders','LastPassUnreadableFolders'){if(-not $scan.PSObject.Properties[$field]){$scan | Add-Member -NotePropertyName $field -NotePropertyValue 0}}
    if(-not $scan.PSObject.Properties['UnreadablePaths']){$scan | Add-Member -NotePropertyName UnreadablePaths -NotePropertyValue @()}
    $entryBudget=if(-not $scan.InitialCompleted -and $MaxInitialEntries -gt 0){$MaxInitialEntries}else{$MaxEntries}
    $queue=New-Object 'System.Collections.Generic.List[string]'
    foreach($part in @($scan.Queue)){$queue.Add([string]$part)}
    if($queue.Count -eq 0){
        $queue.Add('');$scan.Index=0
        # A new pass: the count of the pass just finished is kept until this one is done.
        if($entryBudget -gt 0){$scan.LastPassUnreadableFolders=[int]$scan.UnreadableFolders;$scan.UnreadableFolders=0;$scan.UnreadablePaths=@()}
    }
    # Advance a cursor instead of shifting every queued folder on completion.
    # A large document library can have tens of thousands of pending folders.
    $queueHead=0
    $changed=New-Object 'System.Collections.Generic.List[string]'
    # Untracked files OneDrive already synced only need a baseline recorded. A library with a
    # build or package folder (node_modules, .venv) has tens of thousands of them, so a normal
    # scan hands over at most BaselineBudget; the next scan continues with the ones still untracked.
    $baselineBudget=$BaselineBudget
    $count=0; $until=[DateTime]::UtcNow.AddSeconds($MaxSeconds); $stopped=$false
    $cachedRelative=$null;$cachedEntries=$null;$cachedPosition=0
    [void](Get-LibraryCloudFilesState -Path $Target.SourceRoot)
    try {
        while($queueHead -lt $queue.Count -and $count -lt $entryBudget -and -not $stopped -and [DateTime]::UtcNow -lt $until){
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
                # Any other folder is skipped, but it is counted and the first five are named and
                # logged: what it holds was not swept, so the pass is not complete.
                $scan.UnreadableFolders=[int]$scan.UnreadableFolders+1
                if(@($scan.UnreadablePaths).Count -lt 5){
                    $scan.UnreadablePaths=@(@($scan.UnreadablePaths)+@($relative))
                    try{Add-LibraryLogEntry (Join-Path $DataRoot 'supervisor-error.log') ('{0:u} (non-fatal) A folder could not be read, so the sweep of {1} is not complete: {2} ({3})' -f [DateTime]::UtcNow,$Target.SourceRoot,$relative,$_.Exception.Message)}catch{}
                }
                $folderDone=$true
            }
            if($folderDone){
                $queueHead++;$scan.Index=0;$cachedRelative=$null;$cachedEntries=$null
                if(-not $scan.InitialCompleted){$scan.InitialFoldersVisited=[int]$scan.InitialFoldersVisited+1}
                continue
            }
            $entry=$cachedEntries[$cachedPosition]; $cachedPosition++
            $scan.Index=[int]$scan.Index+1;$count++
            if(($count % 1000) -eq 0 -and (Test-LibraryStopRequested)){$stopped=$true}
            $name=$entry.Name
            $path=if($relative){$relative+'\'+$name}else{$name}
            # OneDrive items are reparse points with a cloud tag; a real junction or symlink
            # could point back into the tree and is never followed or synced.
            if($entry.IsLink){continue}
            if($entry.IsDirectory){
                if($name -ine '.git' -and -not($script:LibraryUserIgnored -and $script:LibraryUserIgnored.Contains($path))){$queue.Add($path)}
                continue
            }
            if(-not $entry.ContentPresent -or $name.StartsWith('~$') -or $name.EndsWith('.tmp') -or $name.StartsWith('.onedrive-sync-monitor-',[StringComparison]::OrdinalIgnoreCase) -or (Test-LibraryIgnoredPath $path)){continue}
            $previous=$Files[$path]
            if(-not $previous -and $entry.CloudState -ge 0 -and ($entry.CloudState -band 0x8)){
                if($baselineBudget -gt 0){$baselineBudget--;$changed.Add($path)}
            }
            elseif(-not $previous -or [string]$previous.Signature -ne $entry.Signature -or -not $previous.ETag){$changed.Add($path)}
            # OneDrive placeholder (0x1) without IN_SYNC (0x8): OneDrive still owes this file.
            elseif($entry.CloudState -ge 0 -and ($entry.CloudState -band 0x1) -and -not($entry.CloudState -band 0x8)){$changed.Add($path)}
        }
    }
    finally { $cachedEntries=$null }
    $passDone=($queueHead -eq $queue.Count)
    $treeComplete=$passDone -and [int]$scan.UnreadableFolders -eq 0
    # Re-check tracked files by size and modified time (no content read). The first cycle after
    # the supervisor starts checks all of them, so edits made while it was stopped or restarting
    # (the watcher was not running) are not left for the slow rolling scan; later cycles check
    # 1,000 in rotation. A cheap .NET stat keeps 30,000 files to a few seconds.
    $known=New-Object 'string[]' $Files.Count
    $Files.Keys.CopyTo($known,0)
    [Array]::Sort($known,[StringComparer]::OrdinalIgnoreCase)
    $knownTarget=if($KnownBudget -lt 0){$known.Length}else{[Math]::Min($KnownBudget,$known.Length)}
    $knownUntil=if($KnownSeconds -gt 0){[DateTime]::UtcNow.AddSeconds($KnownSeconds)}else{[DateTime]::MaxValue}
    $checked=0
    while($checked -lt $knownTarget -and -not $stopped){
        if($checked -gt 0 -and ($checked % 1000) -eq 0 -and ([DateTime]::UtcNow -ge $knownUntil -or (Test-LibraryStopRequested))){break}
        $path=$known[([int]$scan.KnownIndex+$checked)%$known.Length]
        $checked++
        if(-not(Test-LibraryAddressablePath $path) -or (Test-LibraryIgnoredPath $path)){continue}
        try{$info=New-Object IO.FileInfo (ConvertTo-CloudExtendedPath (Resolve-CloudLocalFilePath -Config $Target -RelativePath $path))}catch{continue}
        if(-not $info.Exists){$changed.Add($path); continue}
        # Online-only placeholders are OneDrive's; only files with local content are compared.
        if(([int]$info.Attributes -band 0x441000) -ne 0){continue}
        $entry=$Files[$path]
        if(('{0}|{1}' -f $info.Length,$info.LastWriteTimeUtc.Ticks) -ne [string]$entry.Signature){$changed.Add($path)}
    }
    if($known.Length){$scan.KnownIndex=([int]$scan.KnownIndex+$checked)%$known.Length}
    if(-not $scan.InitialCompleted){
        $scan.InitialEntriesVisited=[long]$scan.InitialEntriesVisited+$count
        # The first pass has visited the whole tree; unreadable folders are reported by count.
        if($passDone){$scan.InitialCompleted=$true}
    }
    $scan.Queue=@($queue.GetRange($queueHead,$queue.Count-$queueHead).ToArray())
    $unique=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $found=New-Object 'System.Collections.Generic.List[string]'
    foreach($path in $changed){if($unique.Add($path)){$found.Add($path)}}
    return [pscustomobject]@{Paths=$found.ToArray(); Scan=$scan; Entries=$count; TreeComplete=$treeComplete; PassDone=$passDone
        UnreadableFolders=[int]$scan.UnreadableFolders; UnreadablePaths=@($scan.UnreadablePaths)
        KnownChecked=$checked; KnownComplete=($KnownBudget -lt 0 -and $checked -ge $known.Length)}
}

function Get-LibraryKnownBudget {
    param([string]$Folder)
    # Every tracked file on the first sweep after the supervisor starts, then 1,000 per sweep.
    if($null -ne $script:LibraryKnownSweepDone -and $script:LibraryKnownSweepDone.ContainsKey($Folder)){return 1000}
    return -1
}

function Set-LibraryKnownSweepDone {
    param([string]$Folder)
    if($null -eq $script:LibraryKnownSweepDone){$script:LibraryKnownSweepDone=@{}}
    $script:LibraryKnownSweepDone[$Folder]=$true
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
    param($Target, [string]$Folder, $Files, [int]$Seconds = 120)
    # Call after scan.json holds the cursor of the previous scan: the new scan starts from it.
    if ($script:LibraryScanJobs.ContainsKey($Folder)) { return }
    if (-not $script:LibraryScanPool -or $script:LibraryScanPool.RunspacePoolStateInfo.State -ne 'Opened') {
        $script:LibraryScanPool = [runspacefactory]::CreateRunspacePool(1, 3, (New-LibrarySessionState -NoGraph), $Host)
        $script:LibraryScanPool.Open()
    }
    # The scan reads its own copy of the tracked map. The cycle adds and removes entries while
    # the scan runs, and enumerating a Hashtable that changes throws, which used to skip the
    # tracked-file check. Entries are replaced, never changed in place, so a shallow copy is enough.
    $copy = [hashtable]::new($Files, [StringComparer]::OrdinalIgnoreCase)
    $shell = [powershell]::Create(); $shell.RunspacePool = $script:LibraryScanPool
    [void]$shell.AddScript({
        param($Target, $Folder, $Files, $Options, $UserIgnored, $KnownBudget, $Root, $Seconds, $LogMaxBytes)
        # A new runspace starts with Continue; the script's functions are written for Stop.
        $ErrorActionPreference = 'Stop'
        $global:DataRoot = $Root
        $global:LibrarySyncOptions = $Options
        $global:LibraryUserIgnored = $UserIgnored
        # The scan logs unreadable folders; without the limit every entry would rotate the log.
        $global:LibraryLogMaxBytes = $LogMaxBytes
        $scan = Read-LibraryScanState -ScanFile (Join-Path $Folder 'scan.json') -SourceRoot $Target.SourceRoot
        Get-LibraryLocalChangedPaths -Target $Target -Files $Files -Scan $scan -MaxEntries 200000 -MaxInitialEntries 400000 -MaxSeconds $Seconds -KnownBudget $KnownBudget
    }).AddArgument($Target).AddArgument($Folder).AddArgument($copy).AddArgument($script:LibrarySyncOptions).AddArgument($script:LibraryUserIgnored).AddArgument((Get-LibraryKnownBudget $Folder)).AddArgument($DataRoot).AddArgument($Seconds).AddArgument($script:LibraryLogMaxBytes)
    $script:LibraryScanJobs[$Folder] = [pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke(); Started = [DateTime]::UtcNow }
}

function Receive-LibraryBackgroundScan {
    param([string]$Folder)
    # The result of a finished scan of this library (see Get-LibraryLocalChangedPaths), or
    # $null while it runs or when it failed. A failed scan saves nothing, so the next one
    # starts from the same cursor and the full tracked-file check is still owed.
    if (-not $script:LibraryScanJobs.ContainsKey($Folder)) { return $null }
    $job = $script:LibraryScanJobs[$Folder]
    if (-not $job.Handle.IsCompleted) { return $null }
    $script:LibraryScanJobs.Remove($Folder)
    try {
        $output = @($job.Shell.EndInvoke($job.Handle))
        foreach ($problem in @($job.Shell.Streams.Error)) { Write-LibrarySupervisorFault $problem }
        return ($output | Where-Object { $_ -and $_.PSObject.Properties['Scan'] } | Select-Object -Last 1)
    } catch {
        Write-LibrarySupervisorFault $_
        return $null
    } finally { $job.Shell.Dispose() }
}

# ---- File classes, end-of-day sweep and parallel transfers --------------------------

$script:LibrarySyncOptions = $null
# The settings of the last config.json that could be read (Path, Options), and the read
# problem last logged, so a problem that lasts is logged once.
$script:LibraryGoodOptions = $null
$script:LibraryConfigProblem = ''

function Get-LibrarySyncOptions {
    # Preferences live in the monitor's config.json; every value has a safe default. A missing
    # or unreadable config.json (the monitor or dashboard may be saving it) keeps the last good
    # settings, so a disabled or moved forced sync never runs on the defaults; with none yet
    # (first start) the defaults are used. Either way it is logged.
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
        # Daily forced sync (same names and defaults as the monitor reads).
        ForcedSyncEnabled = $true
        ForcedSyncTime = '05:00'
        ForcedSyncTimeZone = 'SE Asia Standard Time'
        ForcedSyncMaxMinutes = 150
        ForcedSyncSettleMinutes = 30
        ForcedSyncCatchUpHours = 3
    }
    $configPath = Join-Path (Split-Path -Parent $DataRoot) 'config.json'
    try {
        $raw = Read-LibraryJson $configPath
        if ($raw -isnot [System.Management.Automation.PSCustomObject]) { throw 'it holds no settings' }
        if ($null -ne $raw.HandoffMinutes) { $options.HandoffMinutes = [Math]::Min(240, [Math]::Max(1, [int]$raw.HandoffMinutes)) }
        if ($null -ne $raw.TransferThreads) { $options.TransferThreads = [Math]::Min(8, [Math]::Max(1, [int]$raw.TransferThreads)) }
        if ($null -ne $raw.EndOfDayHour) { $options.EndOfDayHour = [Math]::Min(23, [Math]::Max(0, [int]$raw.EndOfDayHour)) }
        if ($null -ne $raw.ForcedSyncEnabled) { $options.ForcedSyncEnabled = [bool]$raw.ForcedSyncEnabled }
        if ([string]$raw.ForcedSyncTime -match '^([01]\d|2[0-3]):[0-5]\d$') { $options.ForcedSyncTime = [string]$raw.ForcedSyncTime }
        if (-not [string]::IsNullOrWhiteSpace([string]$raw.ForcedSyncTimeZone)) { $options.ForcedSyncTimeZone = [string]$raw.ForcedSyncTimeZone }
        if ($null -ne $raw.ForcedSyncMaxMinutes) { $options.ForcedSyncMaxMinutes = [Math]::Min(600, [Math]::Max(30, [int]$raw.ForcedSyncMaxMinutes)) }
        if ($null -ne $raw.ForcedSyncSettleMinutes) { $options.ForcedSyncSettleMinutes = [Math]::Min(120, [Math]::Max(0, [int]$raw.ForcedSyncSettleMinutes)) }
        if ($null -ne $raw.ForcedSyncCatchUpHours) { $options.ForcedSyncCatchUpHours = [Math]::Min(12, [Math]::Max(0, [int]$raw.ForcedSyncCatchUpHours)) }
        foreach ($name in 'ExcludedPatterns', 'EndOfDayExtensions', 'PriorityExtensions') {
            $value = $raw.$name
            if ($null -ne $value) {
                $list = @(@($value) -join ',' -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
                if ($name -ne 'ExcludedPatterns') { $list = @($list | ForEach-Object { if ($_.StartsWith('.')) { $_.ToLowerInvariant() } else { '.' + $_.ToLowerInvariant() } }) }
                $options.$name = $list
            }
        }
    } catch {
        $kept = $null -ne $script:LibraryGoodOptions -and $script:LibraryGoodOptions.Path -eq $configPath
        $problem = 'config.json could not be read (' + $_.Exception.Message + '); ' + $(if ($kept) { 'the last good settings are kept.' } else { 'the default settings are used.' })
        if ($problem -ne $script:LibraryConfigProblem) {
            $script:LibraryConfigProblem = $problem
            Add-LibraryLogEntry (Join-Path $DataRoot 'supervisor-error.log') ('{0:u} (non-fatal) {1}' -f [DateTime]::UtcNow, $problem)
        }
        if ($kept) { return $script:LibraryGoodOptions.Options.PSObject.Copy() }
        return $options
    }
    $script:LibraryConfigProblem = ''
    $script:LibraryGoodOptions = [pscustomobject]@{ Path = $configPath; Options = $options.PSObject.Copy() }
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
    # A plain last-dot split: [IO.Path]::GetExtension throws on a name with a control
    # character or " < > |, which a file can carry on an SMB share or an older volume.
    $dot = $leaf.LastIndexOf('.')
    $extension = if ($dot -ge 0 -and $dot -lt $leaf.Length - 1) { $leaf.Substring($dot).ToLowerInvariant() } else { '' }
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
    if ($State.LastEveningSweepUtc -and [DateTime]::TryParse([string]$State.LastEveningSweepUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) {
        $last = $parsed.ToLocalTime()
        # A sweep recorded while the clock ran fast counts as done now (see Test-LibraryTimeAhead).
        if (Test-LibraryTimeAhead $last.ToUniversalTime() $Now.ToUniversalTime()) { $last = $Now; $State.LastEveningSweepUtc = $Now.ToUniversalTime().ToString('o') }
    }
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
    # Priority files (the first $PriorityCount) still come first, but a quarter of the budget
    # is kept for the other files, so a long run of waiting drawings cannot hide them; room
    # one class does not use goes to the other. Whatever does not fit is visited from a
    # rotating start, kept per library and per segment.
    $total = [int]$Paths.Count
    $order = New-Object 'System.Collections.Generic.List[string]'
    if ($total -le $Budget) { foreach ($path in $Paths) { $order.Add([string]$path) }; return ,$order.ToArray() }
    if ($null -eq $script:LibraryQueueCursor) { $script:LibraryQueueCursor = @{} }
    $PriorityCount = [Math]::Max(0, [Math]::Min($PriorityCount, $total))
    $otherReserve = [Math]::Min($total - $PriorityCount, [Math]::Floor($Budget / 4))
    foreach ($segment in @(@{ Key = 'Priority'; Offset = 0; Length = $PriorityCount }, @{ Key = 'Other'; Offset = $PriorityCount; Length = $total - $PriorityCount })) {
        $room = $Budget - $order.Count
        if ($segment.Key -eq 'Priority') { $room -= $otherReserve }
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

# One Graph Retry-After pause shared by the main runspace and every transfer worker
# (key PauseUntilUtc, set and honoured by the engine).
$script:LibraryThrottleStore = [hashtable]::Synchronized(@{})

function New-LibraryFailedResult {
    param([string]$Path, $KnownEntry, [string]$Message)
    # A worker that failed without a result changed nothing: keep the verified baseline
    # (FileTracked=$false would make the apply step drop it).
    return [pscustomobject]@{ Pushed = 0; Pulled = 0; Adopted = 0; Deferred = 0; Failed = 1; Errors = @("$Path`: $Message"); Path = $Path; FileTracked = ($null -ne $KnownEntry); FileEntry = $KnownEntry }
}

function Select-LibraryWorkerResult {
    param($Output, [string]$Path, $KnownEntry)
    $result = @($Output) | Where-Object { $_ -and $_.PSObject.Properties['Failed'] } | Select-Object -Last 1
    if (-not $result) { $result = New-LibraryFailedResult -Path $Path -KnownEntry $KnownEntry -Message 'transfer worker returned no result' }
    return $result
}

# While transfers run, OnWait (the library's status refresh) runs this often: one large file can
# take an hour, and the monitor reports a supervisor whose status is 15 minutes old as unavailable.
$script:LibraryTransferStatusSeconds = 30

function Invoke-LibraryTransfers {
    param($Target, [object[]]$Work, [int]$Threads, [int]$BudgetSeconds = 90, [scriptblock]$OnWait = $null)
    # Each work item: Path, KnownEntry, DeferDownload, AllowCreate, DeferMissing (see
    # Get-LibraryHandoffDecision). Returns one result per started item. Items not started
    # before the time budget, a pause or the forced-sync deadline stay queued.
    $results = New-Object 'System.Collections.Generic.List[object]'
    if (-not $Work.Count) { return $results }
    $deadline = [DateTime]::UtcNow.AddSeconds($BudgetSeconds)
    $worker = {
        param($Target, $Item, $Store)
        # A pool runspace starts with Continue; the engine is written for Stop (a failed cmdlet
        # must fail the item, not let the repair go on).
        $ErrorActionPreference = 'Stop'
        try {
            Set-CloudThrottleStore -Store $Store
            # Only the stall rescue may create a cloud file. Any other untracked file whose
            # cloud copy is missing waits for OneDrive (DeferMissing) or goes to review.
            Invoke-CloudPathRepair -Config $Target -RelativePath $Item.Path -AutoCreateIfRemoteMissing:([bool]$Item.AllowCreate) -DeferMissingRemote:([bool]$Item.DeferMissing) -DeferCloudDownload:([bool]$Item.DeferDownload) -NoStateSave -KnownEntry $Item.KnownEntry
        } catch {
            New-LibraryFailedResult -Path $Item.Path -KnownEntry $Item.KnownEntry -Message $_.Exception.Message
        }
    }
    # One thread runs inline. A single item with more threads goes through the pool like any
    # batch, so the status refresh below also runs while one large file transfers.
    if ($Threads -le 1) {
        foreach ($item in $Work) {
            if ([DateTime]::UtcNow -ge $deadline -or (Test-LibraryStopRequested)) { break }
            $results.Add((Select-LibraryWorkerResult -Output (& $worker $Target $item $script:LibraryThrottleStore) -Path $item.Path -KnownEntry $item.KnownEntry))
        }
        return $results
    }
    $pool = Get-LibraryTransferPool -Threads $Threads
    $running = New-Object System.Collections.ArrayList
    $next = 0
    $refreshed = [DateTime]::UtcNow
    while ($next -lt $Work.Count -or $running.Count) {
        while ($running.Count -lt $Threads -and $next -lt $Work.Count) {
            if ([DateTime]::UtcNow -ge $deadline -or (Test-LibraryStopRequested)) { $next = $Work.Count; break }
            $item = $Work[$next]; $next++
            $shell = [powershell]::Create(); $shell.RunspacePool = $pool
            [void]$shell.AddScript($worker).AddArgument($Target).AddArgument($item).AddArgument($script:LibraryThrottleStore)
            [void]$running.Add([pscustomobject]@{ Shell = $shell; Handle = $shell.BeginInvoke(); Path = $item.Path; KnownEntry = $item.KnownEntry })
        }
        foreach ($job in $running.ToArray()) {
            if (-not $job.Handle.IsCompleted) { continue }
            try {
                $results.Add((Select-LibraryWorkerResult -Output @($job.Shell.EndInvoke($job.Handle)) -Path $job.Path -KnownEntry $job.KnownEntry))
            } catch {
                $results.Add((New-LibraryFailedResult -Path $job.Path -KnownEntry $job.KnownEntry -Message $_.Exception.Message))
            } finally { $job.Shell.Dispose(); $running.Remove($job) }
        }
        if ($running.Count) {
            Start-Sleep -Milliseconds 150
            if ($null -ne $OnWait -and ([DateTime]::UtcNow - $refreshed).TotalSeconds -ge $script:LibraryTransferStatusSeconds) {
                $refreshed = [DateTime]::UtcNow
                try { & $OnWait } catch { Write-LibrarySupervisorFault $_ }
            }
        }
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
    static readonly long MaxFileTime = DateTime.MaxValue.ToFileTimeUtc();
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
                // Each entry's time on its own: a date outside DateTime's range (archive tools,
                // broken clocks) is clamped, so it never hides the rest of the folder.
                long fileTime = ((long)(uint)data.Written.dwHighDateTime << 32) | (uint)data.Written.dwLowDateTime;
                if (fileTime < 0) fileTime = 0; else if (fileTime > MaxFileTime) fileTime = MaxFileTime;
                long ticks = DateTime.FromFileTimeUtc(fileTime).Ticks;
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
        # An online-only lock file (synced from another PC) is never held here, and opening it
        # would make OneDrive download it: it means "not busy".
        try { if (([int][IO.File]::GetAttributes($lockPath) -band 0x441000) -ne 0) { continue } } catch { }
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

# After the OneDrive client starts it catches up for a while; a stall signal in that window
# would turn every file unsynced for 10 minutes into a rescue upload.
$script:LibraryStallGraceMinutes = 30

function Get-LibraryOneDriveStartedUtc {
    # When the OneDrive client of this Windows session last started, or $null when it is not
    # running. Cached for a minute: the hand-off decision runs for every queued file.
    $now = [DateTime]::UtcNow
    if ($script:LibraryOneDriveProbe -and ($now - $script:LibraryOneDriveProbe.CheckedUtc).TotalSeconds -lt 60) { return $script:LibraryOneDriveProbe.StartedUtc }
    $session = [Diagnostics.Process]::GetCurrentProcess().SessionId
    $started = $null
    foreach ($process in @(Get-Process -Name OneDrive -ErrorAction SilentlyContinue)) {
        try {
            if ($process.SessionId -ne $session) { continue }
            $time = $process.StartTime.ToUniversalTime()
            if ($null -eq $started -or $time -gt $started) { $started = $time }
        } catch { } finally { $process.Dispose() }
    }
    $script:LibraryOneDriveProbe = [pscustomobject]@{ CheckedUtc = $now; StartedUtc = $started }
    return $started
}

function Test-LibraryOneDriveStall {
    param([DateTime]$NowUtc = (Get-LibraryUtcNow))
    # Written by the alert monitor while OneDrive reports a sync stall or no progress. Ignored
    # for the first 30 minutes after the OneDrive client started: it is catching up.
    $signal = Join-Path $DataRoot 'onedrive-stall.json'
    try {
        if (-not (Test-Path -LiteralPath $signal -PathType Leaf)) { return $false }
        if (($NowUtc - (Get-Item -LiteralPath $signal).LastWriteTimeUtc).TotalMinutes -ge 5) { return $false }
    } catch { return $false }
    $started = Get-LibraryOneDriveStartedUtc
    return ($null -eq $started -or ($NowUtc - $started).TotalMinutes -ge $script:LibraryStallGraceMinutes)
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

function Test-LibraryTimeAhead {
    param($Time, [DateTime]$NowUtc)
    # A stored first-seen time more than 5 minutes ahead of now was written while the clock ran
    # fast (it was then stepped back). Its reader treats it as now and writes now back, so no
    # timer waits for the clock to catch up.
    return ($null -ne $Time -and $Time -gt $NowUtc.AddMinutes(5))
}

function Get-LibraryHandoffSince {
    param($State, [string]$Path, [DateTime]$NowUtc = (Get-LibraryUtcNow))
    if (-not $State.HandoffSince.ContainsKey($Path)) { return $null }
    $parsed = [DateTime]::MinValue
    if ([DateTime]::TryParse([string]$State.HandoffSince[$Path], [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) {
        $since = $parsed.ToUniversalTime()
        if (Test-LibraryTimeAhead $since $NowUtc) { $since = $NowUtc; $State.HandoffSince[$Path] = $NowUtc.ToString('o') }
        return $since
    }
    return $null
}

function Get-LibraryUnsyncedSince {
    param($State, [string]$Path, [DateTime]$NowUtc)
    # First time this supervisor saw the file not synced by OneDrive (kept in the state).
    if ($null -eq $State.UnsyncedSince) { try { $State.UnsyncedSince = [hashtable]::new([StringComparer]::OrdinalIgnoreCase) } catch { return $NowUtc } }
    $parsed = [DateTime]::MinValue
    if ($State.UnsyncedSince.ContainsKey($Path) -and [DateTime]::TryParse([string]$State.UnsyncedSince[$Path], [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) {
        $since = $parsed.ToUniversalTime()
        if (-not (Test-LibraryTimeAhead $since $NowUtc)) { return $since }
    }
    $State.UnsyncedSince[$Path] = $NowUtc.ToString('o')
    return $NowUtc
}

function Get-LibraryHandoffDecision {
    param($Target, $State, [string]$Path, [int]$Minutes, $CloudMissing = $null, [DateTime]$NowUtc = (Get-LibraryUtcNow))
    # Proceed hands the path to a transfer worker with these switches:
    #   DeferDownload  leave a newer cloud version for OneDrive to download first
    #   AllowCreate    may create the cloud file when it has none; only the stall rescue may
    #   DeferMissing   an untracked file with no cloud copy waits for OneDrive instead of review
    # CloudMissing maps a path to when a worker last found its cloud copy missing.
    $decision = [pscustomobject]@{ Action = 'Wait'; Reason = ''; Changed = $false; UnsyncedMinutes = 0; DeferDownload = $false; AllowCreate = $false; DeferMissing = $true }
    $threshold = [TimeSpan]::FromMinutes([Math]::Max(1, $Minutes))
    if (-not (Test-LibraryAddressablePath $Path) -or (Test-LibraryIgnoredPath $Path)) { $decision.Action = 'Proceed'; return $decision }
    $local = Resolve-CloudLocalFilePath -Config $Target -RelativePath $Path
    $item = Get-CloudLocalFileItemIfPresent -LiteralPath $local
    if ($null -ne $item -and $item.PSIsContainer) { $decision.Action = 'Proceed'; return $decision }
    $since = Get-LibraryHandoffSince -State $State -Path $Path -NowUtc $NowUtc
    if ($null -ne $item) {
        # Files On-Demand placeholders are OneDrive working as designed; never re-download them.
        if (-not (Test-LocalContentPresent -Item $item)) { $decision.Action = 'Drop'; $decision.Reason = 'online-only file managed by OneDrive'; return $decision }
        $cloudState = Get-LibraryCloudFilesState -Path $local
        $missingSince = if ($null -ne $CloudMissing -and $CloudMissing.ContainsKey($Path)) { ConvertTo-LibraryUtc $CloudMissing[$Path] } else { $null }
        if (Test-LibraryTimeAhead $missingSince $NowUtc) { $missingSince = $NowUtc; $CloudMissing[$Path] = $NowUtc.ToString('o') }
        if ($cloudState -ge 0 -and ($cloudState -band 0x8)) {
            if ($null -ne $State.UnsyncedSince) { $State.UnsyncedSince.Remove($Path) }
            # In sync here, yet its cloud copy is gone: deleted, renamed or moved in SharePoint, and
            # OneDrive has not applied that yet. Uploading it would bring the file back. It waits
            # for OneDrive; after 24 hours it goes to review.
            if ($null -ne $missingSince) {
                if (($NowUtc - $missingSince).TotalHours -lt 24) { $decision.Reason = 'cloud copy is missing; waiting for OneDrive to apply the cloud change'; return $decision }
                $decision.Action = 'Proceed'; $decision.Reason = 'cloud copy missing for 24 hours'; $decision.DeferMissing = $false; return $decision
            }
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
        if (-not (Test-LibraryOneDriveStall -NowUtc $NowUtc)) { $decision.Reason = 'waiting for OneDrive (not stalled)'; return $decision }
        # A cloud copy missing for 24 hours goes to review here too, instead of waiting for OneDrive forever.
        if ($null -ne $missingSince -and ($NowUtc - $missingSince).TotalHours -ge 24) { $decision.DeferMissing = $false }
        $decision.Action = 'Proceed'; $decision.Reason = 'OneDrive stalled and did not sync it'; $decision.AllowCreate = $true; return $decision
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
    $text='{0:u} (non-fatal) {1}{2}{3}' -f [DateTime]::UtcNow,$ErrorRecord.Exception.Message,[Environment]::NewLine,$ErrorRecord.ScriptStackTrace
    Add-LibraryLogEntry (Join-Path $DataRoot 'supervisor-error.log') $text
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

# ---- Cloud changes OneDrive has not applied yet (awaiting.json) ------------------------
# Cloud changes to files this supervisor does not track (mostly online-only placeholders)
# are only OneDrive's to apply. They are kept, keyed by cloud item id, until the local file
# or placeholder shows them; a deletion (Deleted) until the local file is gone. Metadata only:
# FileInfo reads the directory entry and never opens a placeholder, so nothing here makes
# OneDrive download a file. An entry first seen over 24 hours ago is stale: OneDrive may never
# apply it (its folder was renamed in the cloud first), so it is reported but not waited for.

function Read-LibraryAwaiting {
    param([string]$Folder)
    $awaiting=[hashtable]::new([StringComparer]::Ordinal)
    $path=Join-Path $Folder 'awaiting.json'
    $items=$null
    foreach($candidate in @($path,($path+'.last-good'))){
        if(-not [IO.File]::Exists($candidate)){continue}
        try{$items=@(Read-LibraryJson $candidate); break}catch{}
    }
    foreach($item in @($items)){
        if($null -eq $item -or -not [string]$item.Path){continue}
        $entry=[pscustomobject]@{Path=[string]$item.Path;RemoteId=[string]$item.RemoteId;Size=[long]$item.Size
            LastModifiedUtc=[string]$item.LastModifiedUtc;FirstSeenUtc=[string]$item.FirstSeenUtc;Deleted=[bool]$item.Deleted}
        $awaiting[(Get-LibraryAwaitingKey $entry)]=$entry
    }
    return $awaiting
}

function Get-LibraryAwaitingKey {
    param($Entry)
    if([string]$Entry.RemoteId){return [string]$Entry.RemoteId}
    return 'path:'+[string]$Entry.Path
}

function Save-LibraryAwaiting {
    param([string]$Folder,$Awaiting)
    $items=@($Awaiting.Values | Sort-Object FirstSeenUtc,Path)
    Save-LibraryJson -Value $items -Path (Join-Path $Folder 'awaiting.json') -Stream
}

function Test-LibraryAwaitingCurrent {
    param($Target,$Entry)
    # Applied: the local file or placeholder exists, has the cloud size, and its modified time is
    # within 2 seconds of the cloud time (OneDrive gives the file the cloud time; an online-only
    # placeholder reports the cloud size and time, read from its directory entry, never opened).
    # A local file that is merely newer is not the cloud change. When the feed did not know the
    # cloud time (MinValue), the size is enough. A deletion is applied when the local file is gone.
    try{
        $info=New-Object IO.FileInfo (ConvertTo-CloudExtendedPath (Resolve-CloudLocalFilePath -Config $Target -RelativePath ([string]$Entry.Path)))
        if([bool]$Entry.Deleted -or -not $info.Exists){return ([bool]$Entry.Deleted -and -not $info.Exists)}
        if($info.Length -ne [long]$Entry.Size){return $false}
        $modified=ConvertTo-LibraryUtc $Entry.LastModifiedUtc
        return ($null -eq $modified -or $modified -eq [DateTime]::MinValue -or [Math]::Abs(($info.LastWriteTimeUtc-$modified).TotalSeconds) -le 2)
    }catch{return $false}
}

function Add-LibraryAwaitingItems {
    param($Target,$Awaiting,$Items,[DateTime]$NowUtc)
    # Items from the engine's untracked sink: Path, RemoteId, Size, LastModifiedUtc, Deleted.
    # A deleted item that was awaiting waits on until its local file is gone. Returns $true
    # when awaiting changed.
    $changed=$false
    foreach($item in @($Items)){
        if($null -eq $item){continue}
        $id=[string]$item.RemoteId
        if([bool]$item.Deleted){
            if($id -and $Awaiting.ContainsKey($id)){
                $entry=$Awaiting[$id]
                if(-not $entry.Deleted){$entry.Deleted=$true; $changed=$true}
                if(Test-LibraryAwaitingCurrent -Target $Target -Entry $entry){$Awaiting.Remove($id); $changed=$true}
            }
            continue
        }
        $path=[string]$item.Path
        if(-not $path -or -not (Test-LibraryAddressablePath $path) -or (Test-LibraryIgnoredPath $path)){continue}
        $modified=ConvertTo-LibraryUtc $item.LastModifiedUtc
        $entry=[pscustomobject]@{Path=$path;RemoteId=$id;Size=[long]$item.Size
            LastModifiedUtc=$(if($null -ne $modified){$modified.ToString('o')}else{''});FirstSeenUtc=$NowUtc.ToString('o');Deleted=$false}
        $key=Get-LibraryAwaitingKey $entry
        if(Test-LibraryAwaitingCurrent -Target $Target -Entry $entry){
            if($Awaiting.ContainsKey($key)){$Awaiting.Remove($key); $changed=$true}
            continue
        }
        if($Awaiting.ContainsKey($key)){[void](Get-LibraryAwaitingFirstSeen $Awaiting[$key] $NowUtc); $entry.FirstSeenUtc=$Awaiting[$key].FirstSeenUtc}
        $Awaiting[$key]=$entry; $changed=$true
    }
    return $changed
}

function Get-LibraryAwaitingFirstSeen {
    param($Entry,[DateTime]$NowUtc)
    # FirstSeenUtc as UTC, or $null when unknown. A time ahead of the clock becomes now, in the
    # entry too (see Test-LibraryTimeAhead).
    $first=ConvertTo-LibraryUtc $Entry.FirstSeenUtc
    if(Test-LibraryTimeAhead $first $NowUtc){$first=$NowUtc; $Entry.FirstSeenUtc=$NowUtc.ToString('o')}
    return $first
}

# An awaiting entry first seen this many days ago is dropped: OneDrive will not apply it any
# more (its folder was renamed or moved in the cloud first), and it would fill the report.
$script:LibraryAwaitingMaxDays = 7

function Update-LibraryAwaiting {
    param($Target,[string]$Folder,$Awaiting,[int]$MaxSeconds=0)
    # Removes what OneDrive has applied (or what is ignored now), and what was first seen over
    # LibraryAwaitingMaxDays ago (logged with a count). MaxSeconds 0 checks every entry (forced
    # sync); a normal cycle checks from a rotating start for MaxSeconds.
    # Returns $true when awaiting changed.
    if(-not $Awaiting.Count){return $false}
    $keys=New-Object 'string[]' $Awaiting.Count
    $Awaiting.Keys.CopyTo($keys,0)
    [Array]::Sort($keys,[StringComparer]::Ordinal)
    if($null -eq $script:LibraryAwaitingCursor){$script:LibraryAwaitingCursor=@{}}
    $start=if($MaxSeconds -gt 0){[int]$script:LibraryAwaitingCursor[$Folder] % $keys.Length}else{0}
    $until=[DateTime]::UtcNow.AddSeconds($MaxSeconds)
    $now=Get-LibraryUtcNow
    $changed=$false; $checked=0; $dropped=0
    while($checked -lt $keys.Length){
        if($MaxSeconds -gt 0 -and $checked -gt 0 -and [DateTime]::UtcNow -ge $until){break}
        $key=$keys[($start+$checked)%$keys.Length]; $checked++
        $entry=$Awaiting[$key]
        $seen=[string]$entry.FirstSeenUtc
        $first=Get-LibraryAwaitingFirstSeen $entry $now
        if([string]$entry.FirstSeenUtc -cne $seen){$changed=$true}
        if((Test-LibraryIgnoredPath ([string]$entry.Path)) -or (Test-LibraryAwaitingCurrent -Target $Target -Entry $entry)){$Awaiting.Remove($key); $changed=$true}
        elseif($null -ne $first -and ($now-$first).TotalDays -gt $script:LibraryAwaitingMaxDays){$Awaiting.Remove($key); $changed=$true; $dropped++}
    }
    if($MaxSeconds -gt 0){$script:LibraryAwaitingCursor[$Folder]=$start+$checked}
    if($dropped){Write-CloudLog ('AWAITING-DROPPED {0}: {1} cloud change(s) first seen over {2} days ago were never applied by OneDrive; no longer waited for or reported.' -f $Target.SourceRoot,$dropped,$script:LibraryAwaitingMaxDays)}
    return $changed
}

function Get-LibraryAwaitingPaths {
    param($Awaiting,[int]$First=20,[DateTime]$NowUtc=(Get-LibraryUtcNow))
    # For the forced-sync report: the entries still waited for (first seen in the last 24 hours)
    # first, then the stale ones, each oldest first; old dead entries cannot hide new real ones.
    $fresh={$seen=ConvertTo-LibraryUtc $_.FirstSeenUtc; if($null -ne $seen -and ($NowUtc-$seen).TotalHours -lt 24){0}else{1}}
    return @($Awaiting.Values | Sort-Object $fresh,FirstSeenUtc,Path | Select-Object -First $First | ForEach-Object {[string]$_.Path})
}

function Set-LibraryForcedAwaiting {
    param($Entry,$Awaiting)
    # The forced-sync report of awaiting.json: the entries still waited for (CloudNotApplied),
    # the stale ones (StaleAwaiting, first seen over 24 hours ago or at an unknown time) and the
    # paths of both, fresh ones first.
    $now=Get-LibraryUtcNow; $stale=0
    foreach($item in $Awaiting.Values){
        $first=Get-LibraryAwaitingFirstSeen $item $now
        if($null -eq $first -or ($now-$first).TotalHours -ge 24){$stale++}
    }
    $Entry.CloudNotApplied=$Awaiting.Count-$stale
    $Entry.StaleAwaiting=$stale
    $Entry.NotAppliedPaths=@(Get-LibraryAwaitingPaths -Awaiting $Awaiting -NowUtc $now)
}

function Move-LibraryAwaitingSink {
    param($Feed)
    # The engine's untracked finds of the pages read so far, into awaiting (memory stays bounded).
    if($Feed.Sink.Count){
        if(Add-LibraryAwaitingItems -Target $Feed.Target -Awaiting $Feed.Awaiting -Items $Feed.Sink.ToArray() -NowUtc (Get-LibraryUtcNow)){$Feed.Changed=$true}
        $Feed.Sink.Clear()
    }
}

function Save-LibraryAwaitingFeed {
    param($Feed)
    # Runs before the engine saves its change cursor: what the pages behind that cursor found
    # is on disk first, so a crash or a Graph error never leaves the cursor past entries that
    # were only in memory.
    Move-LibraryAwaitingSink $Feed
    if($Feed.Changed){Save-LibraryAwaiting -Folder $Feed.Folder -Awaiting $Feed.Awaiting; $Feed.Changed=$false}
}

# ---- Untracked files whose cloud copy is missing (cloud-missing.json) -------------------
# Kept beside the state, not in it: Read-CloudState loads only the engine's own keys.

function Read-LibraryCloudMissing {
    param([string]$Folder)
    $since=[hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    # Like Read-LibraryAwaiting: a save cut off inside File.Replace leaves only the previous copy.
    $path=Join-Path $Folder 'cloud-missing.json'
    $saved=$null
    foreach($candidate in @($path,($path+'.last-good'))){
        if(-not [IO.File]::Exists($candidate)){continue}
        try{$saved=Read-LibraryJson $candidate; if($null -ne $saved){break}}catch{}
    }
    if($null -ne $saved){foreach($property in $saved.PSObject.Properties){$since[$property.Name]=[string]$property.Value}}
    # A timer started while the clock ran fast starts now (see Test-LibraryTimeAhead).
    $now=Get-LibraryUtcNow; $changed=$false
    foreach($key in @($since.Keys)){if(Test-LibraryTimeAhead (ConvertTo-LibraryUtc $since[$key]) $now){$since[$key]=$now.ToString('o'); $changed=$true}}
    return [pscustomobject]@{Since=$since;Changed=$changed}
}

function Save-LibraryCloudMissing {
    param([string]$Folder,$CloudMissing)
    Save-LibraryJson -Value $CloudMissing.Since -Path (Join-Path $Folder 'cloud-missing.json') -Stream
    $CloudMissing.Changed=$false
}

function Update-LibraryCloudMissing {
    param($CloudMissing,$State)
    # A timer ends when its path leaves the queue (OneDrive applied the change, or review).
    if(-not $CloudMissing.Since.Count){return}
    $queued=New-LibraryPathSet $State.PendingPaths
    foreach($path in @($CloudMissing.Since.Keys)){
        if(-not $queued.Contains([string]$path)){$CloudMissing.Since.Remove($path); $CloudMissing.Changed=$true}
    }
}

# ---- Queue, selection and transfers of one library -------------------------------------

function Join-LibraryQueue {
    param($State,[object[]]$Paths,[int]$UntrackedCap=5000)
    # The queue, then the new finds, in order and without duplicates. A first pass over a big
    # library can queue tens of thousands of files, so use a set, not Select-Object -Unique.
    # Nothing already queued is dropped, so a queued file keeps its hand-off timers until it
    # is done. New untracked finds are admitted only while fewer than UntrackedCap untracked
    # paths are queued (0: no cap, forced sync); the folder scan finds the others again later.
    # Tracked paths (including cloud changes from the delta feed) are always admitted.
    $merged=New-Object 'System.Collections.Generic.List[string]'
    $seen=New-LibraryPathSet
    $untracked=0
    foreach($candidate in @($State.PendingPaths)){
        $candidate=[string]$candidate
        # Same rule as Test-LibraryAddressablePath, inline: a function call per path is slow here.
        if([string]::IsNullOrWhiteSpace($candidate) -or -not $seen.Add($candidate)){continue}
        if(-not $State.Files.ContainsKey($candidate)){$untracked++}
        $merged.Add($candidate)
    }
    foreach($candidate in @($Paths)){
        $candidate=[string]$candidate
        if([string]::IsNullOrWhiteSpace($candidate) -or $seen.Contains($candidate)){continue}
        if(-not $State.Files.ContainsKey($candidate)){
            if($UntrackedCap -gt 0 -and $untracked -ge $UntrackedCap){continue}
            $untracked++
        }
        [void]$seen.Add($candidate); $merged.Add($candidate)
    }
    return ,$merged.ToArray()
}

function Select-LibraryWork {
    param($Target,$State,$Report=$null,[string]$Root='',[string]$Folder='',$Options,$CloudMissing=$null,
        [switch]$Forced,$Attempts=$null,[DateTime]$NowUtc=(Get-LibraryUtcNow))
    # Chooses the files that are ready: OneDrive finished them, or OneDrive had its turn and
    # missed them. Drawings and native files are looked at first; end-of-day files (.bak,
    # autosaves, Plant 3D databases) wait for the evening sweep. Files still waiting keep
    # their place, so a long queue cannot hide one that is ready. A forced run (Forced) looks
    # at the whole queue, end-of-day files included, with no limit on ready files, and skips
    # paths that already failed twice in the run (Attempts: path -> failures).
    # Returns the work items and what is still waiting; changes the queue and its timers.
    $handoffMinutes=[int]$Options.HandoffMinutes
    $endOfDayDue=Test-LibraryEndOfDaySweepDue -State $State -Hour ([int]$Options.EndOfDayHour)
    # Hash comparison makes a verify-only file cost well under a second, so allow plenty per
    # cycle; the 90-second transfer budget still bounds the time one library can take.
    $readyLimit=if($Forced){[int]::MaxValue}else{100*[int]$Options.TransferThreads}
    $ready=New-Object 'System.Collections.Generic.List[object]'
    $stuck=New-Object 'System.Collections.Generic.List[object]'
    $waiting=0; $endOfDayReady=0; $decisions=0; $stopped=$false; $skipped=0
    $progress=@{Last=[DateTime]::UtcNow}
    # One classification pass: end-of-day files apart, the rest in queue order with
    # drawings and native files first (same order as Get-LibraryQueueOrder).
    $dropped=New-LibraryPathSet
    $endOfDayPaths=New-Object 'System.Collections.Generic.List[string]'
    $priorityPaths=New-Object 'System.Collections.Generic.List[string]'
    $normalPaths=New-Object 'System.Collections.Generic.List[string]'
    $excludedPaths=New-Object 'System.Collections.Generic.List[string]'
    foreach($candidate in @($State.PendingPaths)){
        switch(Get-LibraryFileClass -Path $candidate -Options $Options){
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
        if($null -ne $Report -and ([DateTime]::UtcNow-$progress.Last).TotalSeconds -ge 5){Publish-LibraryProgress $Report $Root 'PreparingQueue' $Candidate; $progress.Last=[DateTime]::UtcNow}
        $decision=Get-LibraryHandoffDecision -Target $Target -State $State -Path $Candidate -Minutes $handoffMinutes -CloudMissing $CloudMissing -NowUtc $NowUtc
        if($decision.UnsyncedMinutes -ge $handoffMinutes -and -not $EndOfDay){
            $stuck.Add([pscustomobject]@{Path=$Candidate;MinutesUnsynced=[int]$decision.UnsyncedMinutes;Decision=$decision})
        }
        if($decision.Action -eq 'Proceed'){
            if($ready.Count -lt $readyLimit){$ready.Add([pscustomobject]@{Path=$Candidate;Decision=$decision})}
            return 'Proceed'
        }
        # Collected and removed in one pass below: rebuilding a long queue per dropped file
        # made hundreds of large temporary arrays each cycle.
        if($decision.Action -eq 'Drop'){[void]$dropped.Add($Candidate); return 'Drop'}
        return 'Wait'
    }
    if($endOfDayDue -or $Forced){
        # Evening pass: look at every end-of-day file (they are few), using up to half the
        # slots so drawings keep moving too. The pass is done when none is ready any more;
        # files still open wait for the next evening, never for working hours.
        $endOfDaySlots=if($Forced){[int]::MaxValue}else{[Math]::Max(1,[int]($readyLimit/2))}
        foreach($candidate in $endOfDayPaths){
            $decisions++
            if(($decisions % 1000) -eq 0 -and (Test-LibraryStopRequested)){$stopped=$true; break}
            if($null -ne $Attempts -and [int]$Attempts[$candidate] -ge 2){$skipped++; continue}
            if($ready.Count -ge $endOfDaySlots){$endOfDayReady++; continue}
            $outcome=& $evaluate $candidate $true
            if($outcome -eq 'Proceed'){$endOfDayReady++}elseif($outcome -eq 'Wait'){$waiting++}
        }
        if($endOfDayDue -and $endOfDayReady -eq 0 -and -not $stopped){$State.LastEveningSweepUtc=$NowUtc.ToString('o')}
    }
    else{$waiting+=$endOfDayPaths.Count}
    if(-not $stopped){
        # Drawings and native files first, then everything else in arrival order. At most 2000
        # per normal cycle; past that the queue is visited from a rotating start, so files
        # behind a long run of waiting files are still examined (see Get-LibraryExamineOrder).
        $budget=if($Forced){[Math]::Max(1,$otherPaths.Count)}else{2000}
        foreach($candidate in (Get-LibraryExamineOrder -Paths $otherPaths -PriorityCount $priorityCount -Budget $budget -Folder $Folder)){
            $decisions++
            if(($decisions % 1000) -eq 0 -and (Test-LibraryStopRequested)){$stopped=$true; break}
            # Two failures in this forced run: it stays queued for the next normal cycle.
            if($null -ne $Attempts -and [int]$Attempts[[string]$candidate] -ge 2){$skipped++; continue}
            if((& $evaluate ([string]$candidate) $false) -eq 'Wait'){$waiting++}
        }
    }
    if($dropped.Count){$State.PendingPaths=Remove-LibraryListPaths $State.PendingPaths $dropped}
    $dropped=$null
    $pendingSet=New-LibraryPathSet $State.PendingPaths
    foreach($stale in @($State.HandoffSince.Keys | Where-Object {-not $pendingSet.Contains([string]$_)})){$State.HandoffSince.Remove($stale)}
    if($null -ne $State.UnsyncedSince){foreach($stale in @($State.UnsyncedSince.Keys | Where-Object {-not $pendingSet.Contains([string]$_)})){$State.UnsyncedSince.Remove($stale)}}
    $pendingSet=$null
    $errors=New-Object 'System.Collections.Generic.List[string]'
    # Paths whose local file is gone need one cloud lookup before any transfer; do those
    # here, then hand the rest to the parallel transfer workers.
    $work=New-Object 'System.Collections.Generic.List[object]'
    # Paths leaving the queue here are collected and filtered out once below.
    $leaving=New-LibraryPathSet
    $busy=0
    foreach($candidate in $ready){
        if(Test-LibraryStopRequested){$stopped=$true; break}
        $path=[string]$candidate.Path
        if($null -ne $Report -and ([DateTime]::UtcNow-$progress.Last).TotalSeconds -ge 5){Publish-LibraryProgress $Report $Root 'PreparingQueue' $path; $progress.Last=[DateTime]::UtcNow}
        if(-not(Test-LibraryAddressablePath $path) -or (Test-LibraryIgnoredPath $path)){[void]$leaving.Add($path);continue}
        try{if(Clear-LibraryGonePath -Target $Target -State $State -Path $path -PendingRemovals $leaving){continue}}
        catch{$errors.Add("$path`: $($_.Exception.Message)");continue}
        # A file open in CAD, Office or Plant 3D is still changing; comparing it now would
        # report a false conflict. It stays queued until the application closes it.
        try{
            $localFull=Resolve-CloudLocalFilePath -Config $Target -RelativePath $path
            $localItem=Get-CloudLocalFileItemIfPresent -LiteralPath $localFull
            if($null -ne $localItem -and -not $localItem.PSIsContainer -and (Test-LocalContentPresent -Item $localItem) -and (Test-LibraryFileBusy -FullPath $localFull -Item $localItem)){$busy++;continue}
        }catch{}
        $known=if($State.Files.ContainsKey($path)){$State.Files[$path]}else{$null}
        $decision=$candidate.Decision
        $work.Add([pscustomobject]@{Path=$path;KnownEntry=$known;DeferDownload=[bool]$decision.DeferDownload
            AllowCreate=[bool]$decision.AllowCreate;DeferMissing=[bool]$decision.DeferMissing})
    }
    if($leaving.Count){$State.PendingPaths=Remove-LibraryListPaths $State.PendingPaths $leaving}
    # The reason costs a few file checks per path, so only the five shown get one.
    $top=@($stuck | Sort-Object MinutesUnsynced -Descending | Select-Object -First 5 | ForEach-Object {
        [pscustomobject]@{Path=$_.Path;MinutesUnsynced=$_.MinutesUnsynced;Reason=(Get-LibraryStuckReason -Target $Target -Path $_.Path -Decision $_.Decision)}})
    return [pscustomobject]@{Work=$work.ToArray();Waiting=($waiting+$busy);Stuck=$top;StuckCount=$stuck.Count;EndOfDayDue=[bool]$endOfDayDue
        Errors=$errors.ToArray();Stopped=$stopped;FailedSkipped=$skipped}
}

function Complete-LibraryWork {
    param($State,[object[]]$Results,$Report,$CloudMissing,$Errors,$Run=$null,$Entry=$null,[DateTime]$NowUtc=(Get-LibraryUtcNow))
    # Applies worker results to the state in memory; the caller saves. Finished and failed
    # paths leave the queue in one pass after the loop; a failure that is not a review goes
    # to the back, so one bad file cannot starve the queue. In a forced run (Run) failures are
    # counted per path, and Select-LibraryWork does not try a path a third time in that run.
    $attempts=if($Run){Get-LibraryForcedMap $Run.Attempts ([string]$Report.Id)}else{$null}
    $failing=if($Run){Get-LibraryForcedMap $Run.Failing ([string]$Report.Id)}else{$null}
    $finished=New-LibraryPathSet
    $requeue=New-Object 'System.Collections.Generic.List[string]'
    # Review list changes are also collected and applied once after the loop.
    $reviewSet=New-LibraryPathSet $State.ReviewPaths
    $reviewLeaving=New-LibraryPathSet
    $reviewJoining=New-Object 'System.Collections.Generic.List[string]'
    foreach($r in @($Results | Where-Object {$null -ne $_})){
        $path=[string]$r.Path
        if($r.PSObject.Properties['Action'] -and [string]$r.Action -eq 'WaitingForOneDrive'){
            # In sync here and no cloud copy: nothing changed. It stays queued and waits for
            # OneDrive to apply the cloud change; its timer starts at the first such answer.
            if(-not $CloudMissing.Since.ContainsKey($path)){$CloudMissing.Since[$path]=$NowUtc.ToString('o'); $CloudMissing.Changed=$true}
            continue
        }
        # The cloud-missing wait ends when the file is handled (done, or sent to review). A
        # transient error (Graph, network, a busy file) says nothing about the cloud copy and
        # keeps the 24-hour wait running.
        if($CloudMissing.Since.ContainsKey($path) -and (-not $r.Failed -or @(@($r.Errors) | Where-Object {Test-LibraryReviewRequired ([string]$_)}).Count)){$CloudMissing.Since.Remove($path); $CloudMissing.Changed=$true}
        if($r.PSObject.Properties['FileTracked']){
            if($r.FileTracked -and $null -ne $r.FileEntry){$State.Files[$path]=$r.FileEntry}
            elseif(-not $r.FileTracked){$State.Files.Remove($path) | Out-Null}
        }
        if(-not $r.Failed -and $r.Deferred -gt 0){
            # OneDrive owes this download. Keep the file queued and start its timer; if
            # OneDrive still has not brought it down after the wait, it is pulled here.
            if(-not $State.HandoffSince.ContainsKey($path)){$State.HandoffSince[$path]=$NowUtc.ToString('o')}
            continue
        }
        $Report.Pushed+=$r.Pushed; $Report.Pulled+=$r.Pulled
        if($Entry){$Entry.Pushed=[int]$Entry.Pushed+[int]$r.Pushed; $Entry.Pulled=[int]$Entry.Pulled+[int]$r.Pulled}
        if(-not $r.Failed){
            [void]$finished.Add($path)
            if($failing){$failing.Remove($path)}
            if($Entry -and [int]$r.Pushed -eq 0 -and [int]$r.Pulled -eq 0){$Entry.Verified=[int]$Entry.Verified+1}
            $State.HandoffSince.Remove($path) | Out-Null
            if($reviewSet.Remove($path)){
                if(-not $reviewJoining.Remove($path)){[void]$reviewLeaving.Add($path)}
                $State.ReviewReasons.Remove($path) | Out-Null
            }
            if($r.Pushed -gt 0 -or $r.Pulled -gt 0){
                $State.LastTransferUtc=[DateTime]::UtcNow.ToString('o')
                $State.LastTransferAction=if($r.Pushed -gt 0){'Pushed'}else{'Pulled'}
                $State.LastTransferPath=$path
                $today=(Get-Date).ToString('yyyy-MM-dd')
                if([string]$State.TransferDay -ne $today){$State.TransferDay=$today;$State.PushedToday=0;$State.PulledToday=0}
                $State.PushedToday=[int]$State.PushedToday+[int]$r.Pushed
                $State.PulledToday=[int]$State.PulledToday+[int]$r.Pulled
            }
            continue
        }
        $reviewError=''
        foreach($e in @($r.Errors)){$Errors.Add([string]$e); if(Test-LibraryReviewRequired ([string]$e)){$reviewError=[string]$e}}
        [void]$finished.Add($path)
        if($reviewError){
            # Already listed: keeps its place. Listed and leaving earlier in this loop: stays.
            if($reviewSet.Add($path)){if(-not $reviewLeaving.Remove($path)){$reviewJoining.Add($path)}}
            $State.ReviewReasons[$path]=$reviewError
            if($failing){$failing.Remove($path)}
        }
        else{
            $requeue.Add($path)
            if($attempts){$attempts[$path]=[int]$attempts[$path]+1; $failing[$path]=[string]@($r.Errors)[0]}
        }
    }
    if($reviewLeaving.Count -or $reviewJoining.Count){$State.ReviewPaths=Add-LibraryListPaths (Remove-LibraryListPaths $State.ReviewPaths $reviewLeaving) $reviewJoining.ToArray()}
    if($finished.Count){$State.PendingPaths=Add-LibraryListPaths (Remove-LibraryListPaths $State.PendingPaths $finished) $requeue.ToArray()}
}

function Invoke-LibraryWork {
    param($Target,$State,[object[]]$Work,$Report,$Options,$CloudMissing,$Errors,$Run=$null,$Entry=$null,[string]$Root='')
    # A normal cycle transfers for at most 90 seconds. A forced run transfers in batches until
    # its deadline; each batch is applied, saved and published, so a crash loses at most one
    # batch of results, which the next pass redoes (every transfer checks the cloud first).
    $batch=if($Run){[Math]::Max(1,[int]$script:ForcedSyncTransferBatch)}else{[Math]::Max(1,$Work.Count)}
    # While transfers run, the library status (and the summary's CheckedUtc) stays fresh.
    $onWait=if($Root){{$Report.CheckedUtc=[DateTime]::UtcNow.ToString('o'); Publish-LibraryReport -Report $Report -Root $Root}}else{$null}
    for($start=0;$start -lt $Work.Count;$start+=$batch){
        if(Test-LibraryStopRequested){break}
        $slice=@($Work[$start..([Math]::Min($Work.Count,$start+$batch)-1)])
        $budget=90
        if($Run){$budget=if($null -ne $script:ForcedSyncDeadlineUtc){[Math]::Max(1,[int][Math]::Ceiling(($script:ForcedSyncDeadlineUtc-(Get-LibraryUtcNow)).TotalSeconds))}else{3600}}
        $results=@(Invoke-LibraryTransfers -Target $Target -Work $slice -Threads ([int]$Options.TransferThreads) -BudgetSeconds $budget -OnWait $onWait)
        Complete-LibraryWork -State $State -Results $results -Report $Report -CloudMissing $CloudMissing -Errors $Errors -Run $Run -Entry $Entry
        if($Run){Save-CloudState $State; Publish-LibraryForcedRecord $Run}
        if($results.Count -lt $slice.Count){break}
    }
}

function Invoke-LibraryCycle {
    param($Mapping,[string]$Root,[switch]$CheckWrite,$Run=$null,[string]$FromStage='CloudChanges')
    # One pass over one library. A normal cycle reads one page of cloud changes and one slice
    # of the local sweep, then transfers for at most 90 seconds. With Run (a forced sync) it
    # runs that run's stages for this library from FromStage: CloudChanges drains the cloud
    # change feed, LocalSweep sweeps the whole tree and every tracked file, Transfers repeats
    # select-and-transfer over the whole queue until nothing is ready. Settle (later, for all
    # libraries) only re-evaluates what is waiting. The same hand-off rules decide every file.
    $folder=Join-Path $Root $Mapping.Id
    $report=[ordered]@{Id=$Mapping.Id; Name=$Mapping.Name; SourceRoot=$Mapping.SourceRoot; LibraryWebUrl=$Mapping.LibraryWebUrl;
        Status=$Mapping.Status; CheckedUtc=[DateTime]::UtcNow.ToString('o'); FilesTracked=0; Pending=0;
        ScanRemainingFolders=0; ScanFoldersVisited=0; ScanEntriesVisited=0; InitialScanComplete=$false; ScanUnreadableFolders=0; ReviewRequired=0; Pushed=0; Pulled=0;
        LastTransferUtc=''; LastTransferAction=''; LastTransferPath=''; PushedToday=0; PulledToday=0; WaitingForOneDrive=0; StuckFiles=@(); EndOfDaySweepDue=$false; Error='';
        Stage='';CurrentItem='';LastProgressUtc='';CycleStartedUtc=[DateTime]::UtcNow.ToString('o')}
    $script:LibraryUserIgnored=Get-LibraryUserIgnored $folder
    [void](Update-LibrarySyncOptions)
    $entry=if($Run){$Run.Entries[[string]$Mapping.Id]}else{$null}
    try {
        if($Mapping.Status -ne 'Discovered'){ return [pscustomobject]$report }
        # Preserve last-known counters while the potentially large state is loading.
        $previousPath=Join-Path $folder 'status.json'
        if(Test-Path -LiteralPath $previousPath){
            # A damaged status file only loses the last-known counters shown while loading.
            $previous=$null
            try{$previous=Read-LibraryJson $previousPath}catch{}
            foreach($field in @('FilesTracked','Pending','ReviewRequired','ScanRemainingFolders','ScanFoldersVisited','ScanEntriesVisited','InitialScanComplete','ScanUnreadableFolders','LastTransferUtc','LastTransferAction','LastTransferPath')){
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
        [void](Remove-LibraryOldScanRecovery -Folder $folder)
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
        $stageIndex=if($Run){[Array]::IndexOf($script:ForcedSyncStages,$FromStage)}else{-1}
        if($stageIndex -lt 3){
            Publish-LibraryProgress $report $Root 'Reviewing'
            if((Clear-LibraryIgnoredPaths -State $state -Folder $folder) -gt 0){Save-CloudState $state}
            Save-LibraryIgnoreFingerprint -Folder $folder
            $reviewProgress={param($path) Publish-LibraryProgress $report $Root 'Reviewing' $path}
            if((Clear-LibraryAbandonedReviewPaths -Target $target -State $state -Folder $folder -OnProgress $reviewProgress) -gt 0){Save-CloudState $state}
            if((Update-LibraryReviewPaths -Target $target -State $state -Folder $folder -OnProgress $reviewProgress) -gt 0){Save-CloudState $state}
        }
        $awaiting=Read-LibraryAwaiting -Folder $folder
        $cloudMissing=Read-LibraryCloudMissing -Folder $folder
        # Files waiting for review are not queued again by the scan (a set: one lookup per path).
        $reviewSet=New-LibraryPathSet $state.ReviewPaths
        $found=New-Object 'System.Collections.Generic.List[string]'
        $scanResult=$null; $backgroundSeconds=120
        if(-not $Run){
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
            $scanSeconds=if($stallBoost){30}elseif($firstPassIdle){25}else{8}
            if($firstPassIdle -and -not $stallBoost){$scanInitial=10000}
            if($stallBoost){$backgroundSeconds=60}
            if($script:LibraryScanAsync){
                # What the last background scan of this library found. The next one starts below,
                # once this one's cursor is saved; it runs while this cycle transfers and the
                # other libraries are processed.
                $scanResult=Receive-LibraryBackgroundScan -Folder $folder
            }
            else{
                $scan=Read-LibraryScanState -ScanFile (Join-Path $folder 'scan.json') -SourceRoot $target.SourceRoot
                $scanResult=Get-LibraryLocalChangedPaths -Target $target -Files $state.Files -Scan $scan -MaxEntries $scanEntries -MaxInitialEntries $scanInitial -MaxSeconds $scanSeconds -KnownBudget (Get-LibraryKnownBudget $folder)
            }
            if($scanResult){foreach($path in $scanResult.Paths){if(-not $reviewSet.Contains($path)){$found.Add($path)}}}
            # The delta check updates and saves this same state object, so no reload is needed.
            # Changes to files it does not track go to awaiting.json, saved before the cursor.
            # (The engine runs the save; it reaches this feed by its distinctive name.)
            Publish-LibraryProgress $report $Root 'ReadingCloudChanges'
            $cycleAwaitingFeed=@{Sink=(New-Object 'System.Collections.Generic.List[object]');Awaiting=$awaiting;Target=$target;Folder=$folder;Changed=$false}
            try{foreach($path in @(Get-CloudRemoteChangedPaths -Config $target -MaxPages 1 -State $state -UntrackedSink $cycleAwaitingFeed.Sink -BeforeCursorSave {Save-LibraryAwaitingFeed $cycleAwaitingFeed})){$found.Add([string]$path)}}
            finally{Save-LibraryAwaitingFeed $cycleAwaitingFeed; $cycleAwaitingFeed=$null}
        }
        else{
            if($stageIndex -le 0){
                Set-LibraryForcedStage -Run $Run -Entry $entry -Stage 'CloudChanges'
                Publish-LibraryProgress $report $Root 'ReadingCloudChanges'
                foreach($path in @(Invoke-LibraryForcedCloudChanges -Target $target -State $state -Folder $folder -Awaiting $awaiting -Run $Run -Entry $entry)){$found.Add([string]$path)}
            }
            if($stageIndex -le 1 -and -not (Test-LibraryStopRequested)){
                Set-LibraryForcedStage -Run $Run -Entry $entry -Stage 'LocalSweep'
                Publish-LibraryProgress $report $Root 'ScanningLocal'
                Invoke-LibraryForcedSweep -Target $target -State $state -Folder $folder -ReviewSet $reviewSet -Run $Run -Entry $entry
            }
            if($stageIndex -le 2){Set-LibraryForcedStage -Run $Run -Entry $entry -Stage 'Transfers'}
        }
        $reviewSet=$null
        Publish-LibraryProgress $report $Root 'PreparingQueue'
        $state.PendingPaths=Join-LibraryQueue -State $state -Paths $found.ToArray() -UntrackedCap $(if($Run){0}else{5000})
        $found=$null
        $options=Update-LibrarySyncOptions
        $errors=New-Object 'System.Collections.Generic.List[string]'
        $attempts=if($Run){Get-LibraryForcedMap $Run.Attempts ([string]$Mapping.Id)}else{$null}
        # A normal cycle selects and transfers once. A forced run repeats until nothing is ready.
        $round=0
        while($true){
            $round++
            $selection=Select-LibraryWork -Target $target -State $state -Report $report -Root $Root -Folder $folder -Options $options -CloudMissing $cloudMissing.Since -Forced:($null -ne $Run) -Attempts $attempts
            foreach($problem in $selection.Errors){$errors.Add($problem)}
            Save-CloudState $state
            if($round -eq 1 -and $scanResult){
                # Only now that its finds are in the saved state: a stop before this point scans
                # those entries again instead of losing them.
                Save-LibraryJson $scanResult.Scan (Join-Path $folder 'scan.json')
                if($scanResult.KnownComplete){Set-LibraryKnownSweepDone $folder}
            }
            if($round -eq 1 -and $script:LibraryScanAsync -and -not $Run){Start-LibraryBackgroundScan -Target $target -Folder $folder -Files $state.Files -Seconds $backgroundSeconds}
            if(-not $selection.Work.Count -or (Test-LibraryStopRequested)){break}
            Publish-LibraryProgress $report $Root 'Transferring'
            Invoke-LibraryWork -Target $target -State $state -Work $selection.Work -Report $report -Options $options -CloudMissing $cloudMissing -Errors $errors -Run $Run -Entry $entry -Root $Root
            if(-not $Run){break}
        }
        $report.WaitingForOneDrive=[int]$selection.Waiting
        $report.StuckFiles=@($selection.Stuck)
        $report.EndOfDaySweepDue=[bool]$selection.EndOfDayDue
        Publish-LibraryProgress $report $Root 'SavingState'
        # A normal cycle re-checks a rotating share of awaiting.json; a forced run checks all of it.
        if(Update-LibraryAwaiting -Target $target -Folder $folder -Awaiting $awaiting -MaxSeconds $(if($Run){0}else{2})){Save-LibraryAwaiting -Folder $folder -Awaiting $awaiting}
        Update-LibraryCloudMissing -CloudMissing $cloudMissing -State $state
        if($cloudMissing.Changed){Save-LibraryCloudMissing -Folder $folder -CloudMissing $cloudMissing}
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
                # Folders the sweep could not read: this pass so far, or the last whole pass.
                $report.ScanUnreadableFolders=[Math]::Max([int]$scan.UnreadableFolders,[int]$scan.LastPassUnreadableFolders)
            }
        }
        $report.Error=if($state.LastFailure){$state.LastFailure}elseif($report.ReviewRequired){[string]$state.ReviewReasons[[string]$state.ReviewPaths[0]]}else{''}
        $report.Status=Get-LibraryWorkStatus -ErrorCount $errors.Count -Pending $report.Pending `
            -Tracked $report.FilesTracked -ScanRemainingFolders $report.ScanRemainingFolders -ReviewCount $report.ReviewRequired
        if($entry){Update-LibraryForcedEntry -Run $Run -Entry $entry -State $state -Awaiting $awaiting -Selection $selection}
    } catch {
        $report.Status='Blocked'; $report.Error=$_.Exception.Message
        # Keep the stack trace next to this library's state. The dashboard only
        # shows a safe one-line message, while this file makes a background
        # failure diagnosable without guessing or exposing it in alerts.
        $detail='{0:u} {1}{2}{3}' -f [DateTime]::UtcNow,$_.Exception.Message,[Environment]::NewLine,$_.ScriptStackTrace
        Add-LibraryLogEntry (Join-Path $folder 'library-error.log') $detail
    }
    finally {
        $report.CheckedUtc=[DateTime]::UtcNow.ToString('o')
        if($report.Status -ne 'Blocked'){$report.Stage='';$report.CurrentItem=''}
        Publish-LibraryReport $report $Root
    }
    return [pscustomobject]$report
}

# ---- Daily forced sync --------------------------------------------------------------------
# Once a day (ForcedSyncTime in ForcedSyncTimeZone) or on request (forced-sync.request), every
# library is brought fully up to date before engineers start work: the whole cloud change
# feed, a full local sweep and the whole queue, then a settle wait. Forced means complete and
# unthrottled, not bolder: the hand-off rules decide every file as in a normal cycle. The run
# record forced-sync.json is written only here; the monitor reports it, the dashboard shows it.
$script:ForcedSyncStages = @('CloudChanges', 'LocalSweep', 'Transfers', 'Settle', 'Done')
# While a run is active one background thread rewrites the record with a fresh HeartbeatUtc
# this often (and within 2 seconds of a published change), also while this thread is inside
# a long transfer, a Graph throttling wait or a sweep.
$script:ForcedSyncHeartbeatSeconds = 20
$script:ForcedSyncSettleIntervalSeconds = 60
$script:ForcedSyncSliceSeconds = 60
$script:ForcedSyncTransferBatch = 500

function Get-LibraryForcedSlot {
    param([DateTime]$NowUtc, [string]$Time, [string]$TimeZoneId)
    # The latest due time at or before now: today's HH:mm in the zone, or yesterday's. Same
    # zone rule and run id (yyyyMMdd-HHmm in the zone) as the monitor's Get-DailySlot.
    try { $zone = [TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId) }
    catch { $zone = [TimeZoneInfo]::CreateCustomTimeZone('UTC+07', [TimeSpan]::FromHours(7), 'UTC+07', 'UTC+07') }
    $local = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::SpecifyKind($NowUtc, 'Utc'), $zone)
    $slot = [DateTime]::SpecifyKind($local.Date, 'Unspecified') + [TimeSpan]::ParseExact($Time, 'hh\:mm', [Globalization.CultureInfo]::InvariantCulture)
    if ($slot -gt $local) { $slot = $slot.AddDays(-1) }
    # A time skipped by a daylight-saving change starts an hour later that day.
    $due = if ($zone.IsInvalidTime($slot)) { $slot.AddHours(1) } else { $slot }
    return [pscustomobject]@{ Id = $slot.ToString('yyyyMMdd-HHmm', [Globalization.CultureInfo]::InvariantCulture); Utc = [TimeZoneInfo]::ConvertTimeToUtc($due, $zone); Local = $slot; Zone = $zone }
}

function Read-LibraryForcedFile {
    param([string]$Root, [string]$Name)
    # Like Read-LibraryAwaiting: a save cut off inside File.Replace (the heartbeat rewrites the
    # record every few seconds) leaves only the previous copy, <name>.last-good.
    $path = Join-Path $Root $Name
    foreach ($candidate in @($path, ($path + '.last-good'))) {
        if (-not [IO.File]::Exists($candidate)) { continue }
        try { $saved = Read-LibraryJson $candidate; if ($null -ne $saved) { return $saved } } catch { }
    }
    return $null
}

function New-LibraryForcedEntry {
    param([string]$Id, [string]$Name, [string]$Status = 'Incomplete', [string]$Message = '')
    # Status: Incomplete until the run decides Completed (the dashboard shows it as "not done
    # yet"; CurrentLibrary names the one being worked on), Blocked, or Skipped.
    return [ordered]@{ Id = $Id; Name = $Name; Status = $Status; CloudChanges = 0; LocalSwept = 0; Pulled = 0; Pushed = 0; Verified = 0
        WaitingForOneDrive = 0; Stuck = 0; Review = 0; Pending = 0; Failed = 0; CloudNotApplied = 0; NotAppliedPaths = @()
        StaleAwaiting = 0; CloudUnresolved = 0; DeltaComplete = $false; SweepComplete = $false; UnreadableFolders = 0; UnreadablePaths = @(); Error = $Message }
}

function New-LibraryForcedRecord {
    param([string]$RunId, [string]$Trigger, [string]$DueLocal, [DateTime]$NowUtc, [int]$MaxMinutes)
    # CurrentLibraryId and SettleUntilUtc are this supervisor's resume position. StopReason is
    # why a finished run stopped early (Get-LibraryStopReason): 'Interactive' lets it continue.
    return [ordered]@{ RunId = $RunId; Trigger = $Trigger; DueLocal = $DueLocal; StartedUtc = $NowUtc.ToString('o'); FinishedUtc = ''
        DeadlineUtc = $NowUtc.AddMinutes($MaxMinutes).ToString('o'); HeartbeatUtc = [DateTime]::UtcNow.ToString('o'); Status = 'Running'
        Stage = 'CloudChanges'; CurrentLibrary = ''; CurrentLibraryId = ''; OneDriveRunning = ($null -ne (Get-LibraryOneDriveStartedUtc))
        SettleUntilUtc = ''; StopReason = ''; Libraries = @(); Summary = '' }
}

function ConvertTo-LibraryForcedRecord {
    param($Saved)
    # A record read back from forced-sync.json, with every field present (missing ones as zero).
    $record = New-LibraryForcedRecord -RunId '' -Trigger '' -DueLocal '' -NowUtc ([DateTime]::UtcNow) -MaxMinutes 0
    foreach ($name in @($record.Keys)) { if ($name -ne 'Libraries' -and $null -ne $Saved.PSObject.Properties[$name]) { $record[$name] = $Saved.$name } }
    $record.Libraries = @(foreach ($library in @($Saved.Libraries)) {
        if ($null -eq $library) { continue }
        $entry = New-LibraryForcedEntry -Id ([string]$library.Id) -Name ([string]$library.Name)
        foreach ($name in @($entry.Keys)) { if ($null -ne $library.PSObject.Properties[$name]) { $entry[$name] = $library.$name } }
        $entry.NotAppliedPaths = @($entry.NotAppliedPaths | Where-Object { $_ })
        $entry
    })
    return $record
}

function Save-LibraryForcedRecord {
    param($Record, [string]$Root)
    Save-LibraryJson -Value $Record -Path (Join-Path $Root 'forced-sync.json') -Stream
}

function Copy-LibraryForcedRecord {
    param($Record)
    $copy = [ordered]@{}
    foreach ($key in $Record.Keys) { $copy[$key] = $Record[$key] }
    $copy.Libraries = @(foreach ($entry in @($Record.Libraries)) { $item = [ordered]@{}; foreach ($key in $entry.Keys) { $item[$key] = $entry[$key] }; $item })
    return $copy
}

function New-LibraryForcedRun {
    param($Record)
    # The active run: its record, the record's library entries by id, and per library the
    # failures of each path in this run (Attempts) and the paths still failing (Failing).
    $entries = @{}
    foreach ($entry in @($Record.Libraries)) { $entries[[string]$entry.Id] = $entry }
    return [pscustomobject]@{ Record = $Record; Entries = $entries; Attempts = @{}; Failing = @{}; Heartbeat = $null; HeartbeatShell = $null; HeartbeatHandle = $null }
}

function Get-LibraryForcedMap {
    param($Maps, [string]$Id)
    if (-not $Maps.ContainsKey($Id)) { $Maps[$Id] = [hashtable]::new([StringComparer]::OrdinalIgnoreCase) }
    return $Maps[$Id]
}

function Publish-LibraryForcedRecord {
    param($Run)
    # The heartbeat thread writes what is published here, with a fresh HeartbeatUtc. It gets a
    # copy, so this thread can go on changing counters while the copy is written.
    if ($null -eq $Run.Heartbeat) { return }
    $Run.Heartbeat.Record = Copy-LibraryForcedRecord $Run.Record
    $Run.Heartbeat.Seq = [int]$Run.Heartbeat.Seq + 1
}

function Start-LibraryForcedHeartbeat {
    param($Run, [string]$Root)
    # The only writer of forced-sync.json while the run is active.
    Initialize-CloudJsonWriter
    $Run.Heartbeat = [hashtable]::Synchronized(@{ Active = $true; Record = $null; Seq = 0; Path = (Join-Path $Root 'forced-sync.json')
        Interval = [Math]::Max(1, [int]$script:ForcedSyncHeartbeatSeconds); Writes = 0; LastWriteUtc = ''; Error = '' })
    Publish-LibraryForcedRecord $Run
    $space = [runspacefactory]::CreateRunspace((New-LibrarySessionState -NoGraph))
    $space.Open()
    $shell = [powershell]::Create(); $shell.Runspace = $space
    [void]$shell.AddScript({
        param($Shared)
        $ErrorActionPreference = 'Stop'
        $written = -1; $last = [DateTime]::MinValue
        while ($Shared.Active) {
            $now = [DateTime]::UtcNow
            $age = ($now - $last).TotalSeconds
            if (($Shared.Seq -ne $written -and $age -ge 2) -or $age -ge $Shared.Interval) {
                $seq = $Shared.Seq; $snapshot = $Shared.Record
                $copy = [ordered]@{}
                foreach ($key in $snapshot.Keys) { $copy[$key] = $snapshot[$key] }
                $copy.HeartbeatUtc = $now.ToString('o')
                try { Save-LibraryJson -Value $copy -Path $Shared.Path -Stream; $Shared.Writes = [int]$Shared.Writes + 1; $Shared.LastWriteUtc = $now.ToString('o') }
                catch { $Shared.Error = $_.Exception.Message }
                $written = $seq; $last = $now
            }
            Start-Sleep -Milliseconds 200
        }
    }).AddArgument($Run.Heartbeat)
    $Run.HeartbeatShell = $shell
    $Run.HeartbeatHandle = $shell.BeginInvoke()
}

function Stop-LibraryForcedHeartbeat {
    param($Run)
    if ($null -eq $Run.HeartbeatShell) { return }
    $Run.Heartbeat.Active = $false
    try { [void]$Run.HeartbeatShell.EndInvoke($Run.HeartbeatHandle) } catch { Write-LibrarySupervisorFault $_ }
    finally {
        $space = $Run.HeartbeatShell.Runspace
        $Run.HeartbeatShell.Dispose(); if ($space) { $space.Dispose() }
        $Run.HeartbeatShell = $null
    }
}

function Set-LibraryForcedStage {
    param($Run, $Entry, [string]$Stage)
    $Run.Record.Stage = $Stage
    $Run.Record.CurrentLibrary = if ($Entry) { [string]$Entry.Name } else { '' }
    $Run.Record.CurrentLibraryId = if ($Entry) { [string]$Entry.Id } else { '' }
    Publish-LibraryForcedRecord $Run
}

function Update-LibraryForcedEntry {
    param($Run, $Entry, $State, $Awaiting, $Selection)
    $Entry.Pending = @($State.PendingPaths).Count
    $Entry.Review = @($State.ReviewPaths).Count
    if ($Selection) { $Entry.WaitingForOneDrive = [int]$Selection.Waiting; $Entry.Stuck = [int]$Selection.StuckCount }
    Set-LibraryForcedAwaiting -Entry $Entry -Awaiting $Awaiting
    $failing = Get-LibraryForcedMap $Run.Failing ([string]$Entry.Id)
    $Entry.Failed = $failing.Count
    $Entry.Error = if ($failing.Count) { [string]@($failing.Values)[0] }
        elseif ([int]$Entry.CloudUnresolved) { (Format-LibraryCount $Entry.CloudUnresolved 'cloud change' 'cloud changes') + ' could not be matched to a local path: the cloud folder could not be read.' }
        elseif ([int]$Entry.UnreadableFolders) { (Format-LibraryCount $Entry.UnreadableFolders 'local folder' 'local folders') + ' could not be read, so the sweep is not complete: ' + (@($Entry.UnreadablePaths) -join ', ') + '.' }
        else { '' }
    Publish-LibraryForcedRecord $Run
}

# How often a drain saves its cursor; a test sets 0 to save after every page.
$script:ForcedSyncCheckpointSeconds = 60

function Invoke-LibraryForcedCloudChanges {
    param($Target, $State, [string]$Folder, $Awaiting, $Run, $Entry)
    # Drains the cloud change feed from the saved cursor to its end. The engine saves the
    # cursor with the tracked paths found so far at least every 60 seconds; before each such
    # save awaiting.json is saved with the untracked items found so far. After each page the
    # callback moves that page's untracked items into awaiting (memory stays bounded) and says
    # whether to stop. Returns the tracked paths found.
    # (The callbacks run inside the engine; their data is reached by this distinctive name.)
    $forcedSyncFeed = @{ Sink = (New-Object 'System.Collections.Generic.List[object]'); Awaiting = $Awaiting; Target = $Target; Folder = $Folder
        Run = $Run; Entry = $Entry; Changed = $false; PublishedUtc = [DateTime]::UtcNow }
    $afterPage = {
        $feed = $forcedSyncFeed
        Move-LibraryAwaitingSink $feed
        $stop = Test-LibraryStopRequested
        if (([DateTime]::UtcNow - $feed.PublishedUtc).TotalSeconds -ge 10) {
            Set-LibraryForcedAwaiting -Entry $feed.Entry -Awaiting $feed.Awaiting
            $null = Publish-LibraryForcedRecord $feed.Run
            $feed.PublishedUtc = [DateTime]::UtcNow
        }
        return $stop
    }
    $result = @{}
    try {
        $paths = @(Get-CloudRemoteChangedPaths -Config $Target -State $State -Drain -ShouldStop $afterPage -CheckpointSeconds $script:ForcedSyncCheckpointSeconds -UntrackedSink $forcedSyncFeed.Sink -Result $result -BeforeCursorSave { Save-LibraryAwaitingFeed $forcedSyncFeed })
    }
    finally { Save-LibraryAwaitingFeed $forcedSyncFeed }
    $Entry.CloudChanges = [int]$Entry.CloudChanges + [int]$result.Tracked + [int]$result.Untracked
    # Changes whose folder could not be read are not in awaiting.json: the drain is not complete.
    $Entry.CloudUnresolved = [int]$Entry.CloudUnresolved + [int]$result.Unresolved
    $Entry.DeltaComplete = [bool]$result.Complete -and [int]$Entry.CloudUnresolved -eq 0
    Set-LibraryForcedAwaiting -Entry $Entry -Awaiting $Awaiting
    Publish-LibraryForcedRecord $Run
    return ,$paths
}

function Read-LibraryForcedScan {
    param([string]$Path, [string]$SourceRoot, [string]$RunId)
    # The forced sweep's own cursor, tied to the run: the normal rolling scan is not disturbed,
    # and a resumed or continued run (same base RunId) continues its sweep while a new run
    # starts a fresh one.
    try {
        $saved = Read-LibraryJson $Path
        if ([string]$saved.RunId -ceq $RunId -and $null -ne $saved.PSObject.Properties['KnownChecked']) {
            $saved.Queue = @($saved.Queue)
            # A cursor saved by 1.8.0 has no TreeDone: its tree pass was done when it was complete.
            if ($null -eq $saved.PSObject.Properties['TreeDone']) { $saved | Add-Member -NotePropertyName TreeDone -NotePropertyValue ([bool]$saved.TreeComplete) }
            return $saved
        }
    } catch { }
    $sweep = New-LibraryScanState -SourceRoot $SourceRoot
    $sweep.InitialCompleted = $true
    # TreeDone: the tree pass got through every folder. TreeComplete: and every one could be read.
    $sweep | Add-Member -NotePropertyMembers ([ordered]@{ RunId = $RunId; TreeDone = $false; TreeComplete = $false; KnownComplete = $false; KnownChecked = 0; Swept = [long]0 })
    return $sweep
}

function Invoke-LibraryForcedSweep {
    param($Target, $State, [string]$Folder, $ReviewSet, $Run, $Entry)
    # One complete pass over the folder tree (every untracked synced file is queued, no 1,000
    # limit), then over every tracked file, in slices of about a minute. After each slice the
    # finds are merged into the queue and saved, then the cursor, so a restart continues.
    $scanFile = Join-Path $Folder 'forced-scan.json'
    $sweep = Read-LibraryForcedScan -Path $scanFile -SourceRoot $Target.SourceRoot -RunId (Get-LibraryForcedBaseRunId $Run.Record)
    # The tree is passed once: a folder that cannot be read is not retried until the deadline,
    # it leaves the sweep incomplete and is named in the run's report.
    while (-not ([bool]$sweep.TreeDone -and [bool]$sweep.KnownComplete)) {
        if (Test-LibraryStopRequested) { break }
        if (-not [bool]$sweep.TreeDone) {
            $result = Get-LibraryLocalChangedPaths -Target $Target -Files $State.Files -Scan $sweep -MaxEntries ([int]::MaxValue) -MaxSeconds $script:ForcedSyncSliceSeconds -KnownBudget 0 -BaselineBudget ([int]::MaxValue)
            $sweep.TreeDone = [bool]$result.PassDone
            $sweep.TreeComplete = [bool]$result.TreeComplete
            $sweep.Swept = [long]$sweep.Swept + $result.Entries
            $Entry.LocalSwept = [long]$Entry.LocalSwept + $result.Entries
        }
        else {
            $remaining = [Math]::Max(0, $State.Files.Count - [int]$sweep.KnownChecked)
            $result = Get-LibraryLocalChangedPaths -Target $Target -Files $State.Files -Scan $sweep -MaxEntries 0 -KnownBudget $remaining -KnownSeconds $script:ForcedSyncSliceSeconds
            $sweep.KnownChecked = [int]$sweep.KnownChecked + $result.KnownChecked
            $sweep.KnownComplete = ([int]$sweep.KnownChecked -ge $State.Files.Count)
        }
        $add = New-Object 'System.Collections.Generic.List[string]'
        foreach ($path in $result.Paths) { if (-not $ReviewSet.Contains($path)) { $add.Add($path) } }
        if ($add.Count) { $State.PendingPaths = Add-LibraryListPaths $State.PendingPaths $add.ToArray(); Save-CloudState $State }
        Save-LibraryJson $sweep $scanFile
        Publish-LibraryForcedRecord $Run
    }
    $Entry.UnreadableFolders = [int]$sweep.UnreadableFolders
    $Entry.UnreadablePaths = @($sweep.UnreadablePaths | Where-Object { $_ })
    $Entry.SweepComplete = [bool]$sweep.TreeComplete -and [bool]$sweep.KnownComplete
    Publish-LibraryForcedRecord $Run
}

function Invoke-LibraryForcedLibrary {
    param($Run, $Entry, $Mappings, [string]$Root, [string]$FromStage)
    $mapping = @($Mappings | Where-Object { $_.Id -eq $Entry.Id }) | Select-Object -First 1
    if ($null -eq $mapping -or $mapping.Status -ne 'Discovered') {
        $Entry.Status = 'Blocked'; $Entry.Error = 'OneDrive no longer reports this library as available.'
        Publish-LibraryForcedRecord $Run
        return
    }
    $Run.Record.OneDriveRunning = ($null -ne (Get-LibraryOneDriveStartedUtc))
    Set-LibraryForcedStage -Run $Run -Entry $Entry -Stage $FromStage
    $report = Invoke-LibraryCycle -Mapping $mapping -Root $Root -Run $Run -FromStage $FromStage
    if ($report.Status -eq 'Blocked') { $Entry.Status = 'Blocked'; $Entry.Error = [string]$report.Error }
    elseif ($report.Status -eq 'ReadVerified_WriteNotVerified') { $Entry.Status = 'Blocked'; $Entry.Error = 'Write access to this library is not verified.' }
    Publish-LibraryForcedRecord $Run
}

function Wait-LibraryForcedSettle {
    param([int]$Seconds)
    # A second at a time, so a pause still ends the run within about a second.
    for ($i = 0; $i -lt $Seconds -and -not (Test-LibraryStopRequested); $i++) { Start-Sleep -Seconds 1 }
}

function Invoke-LibraryForcedSettle {
    param($Run, $Mappings, [string]$Root)
    # Every ForcedSyncSettleIntervalSeconds, re-evaluates the libraries that still have files
    # waiting for OneDrive (hand-off timers) or cloud changes OneDrive has not applied, and
    # transfers what became ready. Ends when nothing waits, at SettleUntilUtc, or on a stop or
    # the deadline. Returns $true when it ended on the settle limit with work left.
    $until = ConvertTo-LibraryUtc $Run.Record.SettleUntilUtc
    while ($true) {
        $open = @($Run.Record.Libraries | Where-Object { $_.Status -eq 'Incomplete' -and ([int]$_.WaitingForOneDrive -gt 0 -or [int]$_.CloudNotApplied -gt 0) })
        if (-not $open.Count -or (Test-LibraryStopRequested)) { return $false }
        if ($null -eq $until -or (Get-LibraryUtcNow) -ge $until) { return $true }
        Wait-LibraryForcedSettle -Seconds $script:ForcedSyncSettleIntervalSeconds
        foreach ($entry in $open) {
            if (Test-LibraryStopRequested) { return $false }
            Invoke-LibraryForcedLibrary -Run $Run -Entry $entry -Mappings $Mappings -Root $Root -FromStage 'Settle'
        }
    }
}

function Format-LibraryCount {
    param([long]$Count, [string]$One, [string]$Many)
    if ($Count -eq 1) { return "1 $One" }
    return "$Count $Many"
}

function Complete-LibraryForcedRun {
    param($Run, [string]$StopReason = '', [bool]$SettleLimit = $false, $Failure = $null)
    # Done: the status of each library and of the run, and a one-sentence summary. Files in
    # review never prevent Completed; their count is in the report.
    $record = $Run.Record
    $active = @($record.Libraries | Where-Object { $_.Status -ne 'Skipped' })
    $totals = @{ Blocked = 0; Unfinished = 0; Unresolved = 0; Stuck = 0; Waiting = 0; NotApplied = 0; Stale = 0; Failed = 0; Pending = 0; Review = 0; Unreadable = 0 }
    $unreadablePaths = New-Object 'System.Collections.Generic.List[string]'
    foreach ($entry in $active) {
        $totals.Review += [int]$entry.Review
        $totals.Stale += [int]$entry.StaleAwaiting
        if ($entry.Status -eq 'Blocked') { $totals.Blocked++; continue }
        $totals.Unresolved += [int]$entry.CloudUnresolved
        $totals.Unreadable += [int]$entry.UnreadableFolders
        foreach ($path in @($entry.UnreadablePaths)) { if ($path -and $unreadablePaths.Count -lt 5) { $unreadablePaths.Add([string]$path) } }
        $finished = [bool]$entry.DeltaComplete -and [bool]$entry.SweepComplete
        $clean = $finished -and [int]$entry.Pending -eq 0 -and [int]$entry.WaitingForOneDrive -eq 0 -and [int]$entry.Stuck -eq 0 -and
            [int]$entry.CloudNotApplied -eq 0 -and [int]$entry.Failed -eq 0 -and -not [string]$entry.Error
        $entry.Status = if ($clean) { 'Completed' } else { 'Incomplete' }
        if (-not $finished) { $totals.Unfinished++ }
        $totals.Stuck += [int]$entry.Stuck
        $totals.Waiting += [Math]::Max(0, [int]$entry.WaitingForOneDrive - [int]$entry.Stuck)
        $totals.NotApplied += [int]$entry.CloudNotApplied
        $totals.Failed += [int]$entry.Failed
        $totals.Pending += [int]$entry.Pending
    }
    $reasons = New-Object 'System.Collections.Generic.List[string]'
    switch ($StopReason) {
        'Paused' { $reasons.Add('sync was paused by the operator') }
        'Interactive' { $reasons.Add('sync was paused for a manual action') }
        'Deadline' { $reasons.Add('the deadline passed with work left') }
    }
    if ($SettleLimit) { $reasons.Add('the settle time ended with work left') }
    if ($null -ne $Failure) { $reasons.Add('the run stopped on an error: ' + $Failure.Exception.Message) }
    if (-not $active.Count) { $reasons.Add('no library was available to sync') }
    if ($totals.Blocked) { $reasons.Add((Format-LibraryCount $totals.Blocked 'library was blocked' 'libraries were blocked')) }
    if ($totals.Unfinished) { $reasons.Add((Format-LibraryCount $totals.Unfinished 'library was not fully read and swept' 'libraries were not fully read and swept')) }
    if ($totals.Unreadable) { $reasons.Add((Format-LibraryCount $totals.Unreadable 'local folder could not be read' 'local folders could not be read') + ' (' + ($unreadablePaths -join ', ') + ')') }
    if ($totals.Unresolved) { $reasons.Add((Format-LibraryCount $totals.Unresolved 'cloud change could not be matched to a local path' 'cloud changes could not be matched to a local path')) }
    if ($totals.Stuck) { $reasons.Add((Format-LibraryCount $totals.Stuck 'file is stuck' 'files are stuck')) }
    if ($totals.Waiting) { $reasons.Add((Format-LibraryCount $totals.Waiting 'file is still waiting for OneDrive' 'files are still waiting for OneDrive')) }
    if ($totals.NotApplied) { $reasons.Add((Format-LibraryCount $totals.NotApplied 'cloud change is not yet applied by OneDrive' 'cloud changes are not yet applied by OneDrive')) }
    if ($totals.Failed) { $reasons.Add((Format-LibraryCount $totals.Failed 'file failed' 'files failed')) }
    if (-not $reasons.Count -and $totals.Pending) { $reasons.Add((Format-LibraryCount $totals.Pending 'file is still queued' 'files are still queued')) }
    $completed = -not $reasons.Count -and -not @($active | Where-Object { $_.Status -ne 'Completed' }).Count
    $record.Status = if ($null -ne $Failure) { 'Failed' } elseif ($completed) { 'Completed' } else { 'Incomplete' }
    $record.Summary = if ($completed) {
        $text = (Format-LibraryCount $active.Count 'library is' 'libraries are') + ' up to date'
        if ($totals.Review) { $text += '; ' + (Format-LibraryCount $totals.Review 'file waits' 'files wait') + ' for manual review' }
        # Stale awaiting entries do not hold the run, but the summary must not hide them.
        if ($totals.Stale) { $text += '; ' + (Format-LibraryCount $totals.Stale 'cloud change has' 'cloud changes have') + ' not been applied by OneDrive for over 24 hours' }
        $text + '.'
    } else { 'Forced sync did not complete: ' + ($reasons -join '; ') + '.' }
    $record.StopReason = $StopReason
    $record.Stage = 'Done'; $record.CurrentLibrary = ''; $record.CurrentLibraryId = ''
    $record.FinishedUtc = (Get-LibraryUtcNow).ToString('o'); $record.HeartbeatUtc = [DateTime]::UtcNow.ToString('o')
}

function Invoke-LibraryForcedRun {
    param($Record, $Mappings, [string]$Root, $Options)
    # Runs a new or resumed run from the stage and library its record names. Libraries are
    # taken in record order; those before CurrentLibraryId finished their first three stages.
    $run = New-LibraryForcedRun $Record
    $script:ForcedSyncDeadlineUtc = ConvertTo-LibraryUtc $Record.DeadlineUtc
    $settleLimit = $false; $failure = $null
    try {
        Start-LibraryForcedHeartbeat -Run $run -Root $Root
        $entries = @($Record.Libraries)
        if ([Array]::IndexOf($script:ForcedSyncStages, [string]$Record.Stage) -lt 3) {
            $first = 0
            for ($i = 0; $i -lt $entries.Count; $i++) { if ($Record.CurrentLibraryId -and [string]$entries[$i].Id -eq [string]$Record.CurrentLibraryId) { $first = $i } }
            $resumeStage = if ($Record.CurrentLibraryId) { [string]$Record.Stage } else { 'CloudChanges' }
            for ($i = $first; $i -lt $entries.Count -and -not (Test-LibraryStopRequested); $i++) {
                if ($entries[$i].Status -in @('Skipped', 'Blocked')) { continue }
                Invoke-LibraryForcedLibrary -Run $run -Entry $entries[$i] -Mappings $Mappings -Root $Root -FromStage $(if ($i -eq $first) { $resumeStage } else { 'CloudChanges' })
            }
            if (-not (Test-LibraryStopRequested)) {
                $Record.SettleUntilUtc = (Get-LibraryUtcNow).AddMinutes([int]$Options.ForcedSyncSettleMinutes).ToString('o')
                Set-LibraryForcedStage -Run $run -Entry $null -Stage 'Settle'
            }
        }
        if ([string]$Record.Stage -eq 'Settle') { $settleLimit = Invoke-LibraryForcedSettle -Run $run -Mappings $Mappings -Root $Root }
    } catch {
        $failure = $_
        Write-LibrarySupervisorFault $_
    } finally {
        Stop-LibraryForcedHeartbeat -Run $run
        $stopReason = Get-LibraryStopReason
        $script:ForcedSyncDeadlineUtc = $null
        Complete-LibraryForcedRun -Run $run -StopReason $stopReason -SettleLimit $settleLimit -Failure $failure
        Save-LibraryForcedRecord $Record $Root
        Remove-LibraryForcedRequest -Record $Record -Root $Root
    }
}

function Remove-LibraryForcedRequest {
    param($Record, [string]$Root)
    # A forced-sync.request made before this run started (the dashboard read the record just
    # before the run began) was satisfied by it: it is deleted, so it does not start a second
    # full run. One made after the start is a new request and stays. A request without a
    # readable RequestedUtc is dated by its file.
    $path = Join-Path $Root 'forced-sync.request'
    try {
        if (-not [IO.File]::Exists($path)) { return }
        $started = ConvertTo-LibraryUtc $Record.StartedUtc
        if ($null -eq $started) { return }
        $requested = $null
        try { $requested = ConvertTo-LibraryUtc (Read-LibraryJson $path).RequestedUtc } catch { }
        if ($null -eq $requested) { $requested = [IO.File]::GetLastWriteTimeUtc($path) }
        if ($requested -le $started) { [IO.File]::Delete($path) }
    } catch { Write-LibrarySupervisorFault $_ }
}

function Get-LibraryForcedBaseRunId {
    param($Record)
    # The RunId a continuation ('<RunId>-2', '-3' ...) continues; a run's own id otherwise.
    $runId = [string]$Record.RunId
    if ([string]$Record.Trigger -eq 'Resume' -and $runId -match '^(.+)-\d+$') { return $Matches[1] }
    return $runId
}

function Get-LibraryForcedSyncAction {
    param([DateTime]$NowUtc, $Options, [string]$Root)
    # What forced sync needs now, or $null:
    #   Resume  a Running record whose deadline is ahead (the supervisor restarted during it)
    #   Close   a Running record whose deadline passed: it ends Incomplete
    #   Run     the day's run is due (Trigger Schedule); a run paused for a manual action
    #           continues before its deadline (Trigger Resume, '<RunId>-2', '-3' ...); or
    #           forced-sync.request exists (Manual)
    #   Missed  the day's run did not start within ForcedSyncCatchUpHours of its due time,
    #           even if the supervisor was running (busy) then: recorded Failed
    #   Skip    mark the day's run handled without running it (forced sync is off, or this
    #           is the first start with forced sync and the due time is long past)
    # A day's run is handled once its id is in forced-sync-schedule.json or in the record.
    $record = Read-LibraryForcedFile $Root 'forced-sync.json'
    if ($null -ne $record -and [string]$record.Status -eq 'Running') {
        $deadline = ConvertTo-LibraryUtc $record.DeadlineUtc
        return [pscustomobject]@{ Action = $(if ($null -ne $deadline -and $deadline -gt $NowUtc) { 'Resume' } else { 'Close' }); Record = $record; Slot = $null; Trigger = [string]$record.Trigger }
    }
    $slot = Get-LibraryForcedSlot -NowUtc $NowUtc -Time ([string]$Options.ForcedSyncTime) -TimeZoneId ([string]$Options.ForcedSyncTimeZone)
    $schedule = Read-LibraryForcedFile $Root 'forced-sync-schedule.json'
    $handled = ([string]$schedule.LastScheduledRunId -ceq $slot.Id) -or ($null -ne $record -and (Get-LibraryForcedBaseRunId $record) -ceq $slot.Id)
    if (-not $handled) {
        $action = if (-not $Options.ForcedSyncEnabled) { 'Skip' }
            elseif ($NowUtc -le $slot.Utc.AddHours([int]$Options.ForcedSyncCatchUpHours)) { 'Run' }
            elseif ($null -eq $schedule) { 'Skip' }
            else { 'Missed' }
        return [pscustomobject]@{ Action = $action; Record = $record; Slot = $slot; Trigger = 'Schedule' }
    }
    # A pause for a manual action does not use up the run: it continues once the pause lifts
    # (the caller does not start runs while paused), until the run's own deadline.
    if ($null -ne $record -and [string]$record.Status -eq 'Incomplete' -and [string]$record.StopReason -eq 'Interactive') {
        $deadline = ConvertTo-LibraryUtc $record.DeadlineUtc
        if ($null -ne $deadline -and $deadline -gt $NowUtc) { return [pscustomobject]@{ Action = 'Run'; Record = $record; Slot = $slot; Trigger = 'Resume' } }
    }
    if ([IO.File]::Exists((Join-Path $Root 'forced-sync.request'))) { return [pscustomobject]@{ Action = 'Run'; Record = $record; Slot = $slot; Trigger = 'Manual' } }
    return $null
}

function Start-LibraryForcedRun {
    param($Action, $Mappings, [string]$Root, $Options, [DateTime]$NowUtc)
    $invariant = [Globalization.CultureInfo]::InvariantCulture
    $deadline = $null
    if ($Action.Trigger -eq 'Schedule') { $runId = $Action.Slot.Id; $due = $Action.Slot.Local }
    elseif ($Action.Trigger -eq 'Resume') {
        # The continuation of a run paused for a manual action: next number, same due time and
        # deadline. Its sweep continues where the paused run's ended (same base RunId).
        $base = Get-LibraryForcedBaseRunId $Action.Record
        $number = 2
        if ([string]$Action.Record.RunId -ne $base) { $number = 1 + [int]([string]$Action.Record.RunId).Substring($base.Length + 1) }
        $runId = $base + '-' + $number
        $dueText = [string]$Action.Record.DueLocal
        $deadline = (ConvertTo-LibraryUtc $Action.Record.DeadlineUtc).ToString('o')
    }
    else {
        # Unique per request and never the scheduled run's id.
        $due = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::SpecifyKind($NowUtc, 'Utc'), $Action.Slot.Zone)
        $runId = $due.ToString('yyyyMMdd-HHmm', $invariant) + '-M'
        if ($null -ne $Action.Record -and [string]$Action.Record.RunId -ceq $runId) { $runId = $due.ToString('yyyyMMdd-HHmmss', $invariant) + '-M' }
    }
    if ($Action.Trigger -ne 'Resume') { $dueText = $due.ToString('yyyy-MM-ddTHH:mm:ss', $invariant) }
    $record = New-LibraryForcedRecord -RunId $runId -Trigger $Action.Trigger -DueLocal $dueText -NowUtc $NowUtc -MaxMinutes ([int]$Options.ForcedSyncMaxMinutes)
    if ($deadline) { $record.DeadlineUtc = $deadline }
    $record.Libraries = @(foreach ($mapping in @($Mappings)) {
        if ($mapping.Status -eq 'Discovered') { New-LibraryForcedEntry -Id $mapping.Id -Name $mapping.Name }
        else { New-LibraryForcedEntry -Id $mapping.Id -Name $mapping.Name -Status 'Skipped' -Message ('Not synced: ' + $mapping.Status) }
    })
    # The record first: after a crash from here on the run resumes. The request goes last; a
    # crash before that only repeats a run, which finds nothing left to do.
    Save-LibraryForcedRecord $record $Root
    if ($Action.Trigger -eq 'Schedule') { Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = $runId }) (Join-Path $Root 'forced-sync-schedule.json') }
    Remove-Item -LiteralPath (Join-Path $Root 'forced-sync.request') -Force -ErrorAction SilentlyContinue
    Invoke-LibraryForcedRun -Record $record -Mappings $Mappings -Root $Root -Options $Options
}

function Invoke-LibraryForcedSyncCheck {
    param($Mappings, [string]$Root)
    # Called by the supervisor loop (continuous mode) after event ingestion. Never starts or
    # resumes a run while sync is paused: a pause that came after the loop's own check would
    # stop it at once and use up the day. Waiting for the pause uses up nothing.
    if (Test-LibraryStopRequested) { return }
    $now = Get-LibraryUtcNow
    $options = Update-LibrarySyncOptions
    $action = Get-LibraryForcedSyncAction -NowUtc $now -Options $options -Root $Root
    if ($null -eq $action) { return }
    switch ($action.Action) {
        'Resume' { Invoke-LibraryForcedRun -Record (ConvertTo-LibraryForcedRecord $action.Record) -Mappings $Mappings -Root $Root -Options $options }
        'Close' {
            $record = ConvertTo-LibraryForcedRecord $action.Record
            foreach ($entry in $record.Libraries) { if ($entry.Status -notin @('Skipped', 'Blocked')) { $entry.Status = 'Incomplete' } }
            $record.Summary = 'Forced sync did not complete: the supervisor stopped during the run (last stage: ' + [string]$record.Stage + ') and the deadline passed before it could continue.'
            $record.Status = 'Incomplete'; $record.Stage = 'Done'; $record.CurrentLibrary = ''; $record.CurrentLibraryId = ''
            $record.FinishedUtc = $now.ToString('o'); $record.HeartbeatUtc = [DateTime]::UtcNow.ToString('o')
            Save-LibraryForcedRecord $record $Root
        }
        'Run' { Start-LibraryForcedRun -Action $action -Mappings $Mappings -Root $Root -Options $options -NowUtc $now }
        'Missed' {
            $record = New-LibraryForcedRecord -RunId $action.Slot.Id -Trigger 'Schedule' -DueLocal $action.Slot.Local.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) -NowUtc $now -MaxMinutes 0
            $record.StartedUtc = ''; $record.DeadlineUtc = ''; $record.FinishedUtc = $now.ToString('o'); $record.Status = 'Failed'; $record.Stage = 'Done'
            $record.Summary = 'The forced sync due at ' + $action.Slot.Local.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ' was missed: it did not start within the ' + [int]$options.ForcedSyncCatchUpHours + '-hour catch-up window (the supervisor was not running, or was busy).'
            Save-LibraryForcedRecord $record $Root
            Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = $action.Slot.Id }) (Join-Path $Root 'forced-sync-schedule.json')
        }
        'Skip' { Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = $action.Slot.Id }) (Join-Path $Root 'forced-sync-schedule.json') }
    }
}

# ---- Supervisor loop ------------------------------------------------------------------------

function Repair-LibraryInterruptedPulls {
    param($Mappings, [string]$Root)
    # A pull cut off by a crash or power cut leaves its partial and backup files beside the
    # file. The engine's pull journal (one per user) settles this library's before any cycle
    # touches it; what it did is logged.
    foreach ($mapping in @($Mappings | Where-Object Status -eq 'Discovered')) {
        $configFile = Join-Path (Join-Path $Root $mapping.Id) 'config.json'
        if (-not (Test-Path -LiteralPath $configFile -PathType Leaf)) { continue }
        try {
            $settled = Repair-CloudInterruptedPulls -Config (Read-LibraryJson $configFile)
            $counts = @(foreach ($count in $settled.PSObject.Properties) { if ([int]$count.Value) { '{0} {1}' -f $count.Name, $count.Value } })
            if ($counts.Count) { Write-CloudLog ('PULL-JOURNAL {0}: {1}' -f $mapping.Name, ($counts -join ', ')) }
        } catch { Write-LibrarySupervisorFault $_ }
    }
}

function Invoke-LibrarySupervisor {
    param([string]$Root, [switch]$Once, [switch]$VerifyWrite, [string]$LibraryId = '', $Watchers = @{})
    $stop = Join-Path $Root 'supervisor.stop'
    $continuous = -not $Once -and -not $VerifyWrite
    $pullsSettled = [bool]$VerifyWrite
    # Check the stop request before the first cycle too: a supervisor started while a manual
    # action holds sync paused must not run a cycle and save a stale state over that action.
    # A one-shot check (-Once, -VerifyWrite) is that manual action, so it always runs once.
    while ($Once -or $VerifyWrite -or -not (Test-Path -LiteralPath $stop)) {
        $mappings = @(Get-SyncMappings)
        if ($LibraryId -and $LibraryId -notin @($mappings.Id)) { throw 'Requested library is not currently mapped.' }
        if ($VerifyWrite) { $mappings = @($mappings | Where-Object Id -eq $LibraryId) }
        if (-not $pullsSettled) { Repair-LibraryInterruptedPulls -Mappings $mappings -Root $Root; $pullsSettled = $true }
        if ($continuous) {
            # Event ingestion can itself read/write a large state file. Publish
            # before it, not only after entering Invoke-LibraryCycle.
            foreach ($mapping in @($mappings | Where-Object Status -eq 'Discovered')) {
                $eventReport = [ordered]@{ Id = $mapping.Id; Name = $mapping.Name; SourceRoot = $mapping.SourceRoot; LibraryWebUrl = $mapping.LibraryWebUrl; Error = '' }
                $eventStatus = Join-Path (Join-Path $Root $mapping.Id) 'status.json'
                if (Test-Path -LiteralPath $eventStatus) {
                    # A damaged status file is treated as absent; it must not stop the supervisor.
                    $eventPrevious = $null
                    try { $eventPrevious = Read-LibraryJson $eventStatus } catch { }
                    if ($null -ne $eventPrevious) { foreach ($property in $eventPrevious.PSObject.Properties) { $eventReport[$property.Name] = $property.Value } }
                }
                $eventReport.Error = ''
                Publish-LibraryProgress $eventReport $Root 'ReadingEvents'
            }
            # A watcher or event fault must not stop sync for every library.
            try { Register-LibraryWatchers -Mappings $mappings -Watchers $Watchers } catch { Write-LibrarySupervisorFault $_ }
            try { Add-LibraryFileEvents -Root $Root -Watchers $Watchers } catch { Write-LibrarySupervisorFault $_ }
            # A forced-sync fault is recorded in its run record; normal sync goes on.
            try { Invoke-LibraryForcedSyncCheck -Mappings $mappings -Root $Root } catch { Write-LibrarySupervisorFault $_ }
            if (Test-Path -LiteralPath $stop) { break }
        }
        $priorStatus = Join-Path $Root 'status.json'
        $priorLibraries = @()
        if (-not $VerifyWrite -and (Test-Path -LiteralPath $priorStatus)) {
            try { $priorLibraries = @((Read-LibraryJson $priorStatus -MaxBytes $script:LibrarySummaryMaxBytes).Libraries) } catch { $priorLibraries = @() }
        }
        $missing = @(Select-LibraryMissingReports -Prior $priorLibraries -Mappings $mappings)
        $reports = @()
        foreach ($mapping in $mappings) {
            # A pause also stops between libraries, so the dashboard's manual action waits for
            # one library at most.
            if ($continuous -and (Test-Path -LiteralPath $stop)) { break }
            $reports += @(Invoke-LibraryCycle -Mapping $mapping -Root $Root -CheckWrite:($VerifyWrite -and $mapping.Id -eq $LibraryId))
            if (-not $VerifyWrite) {
                # Publish after every library so a long cycle on one library does not
                # make the others look stale. Unprocessed libraries keep their last report.
                $done = @($reports.Id)
                $waiting = @($priorLibraries | Where-Object { $_ -and $_.Id -in @($mappings.Id) -and $_.Id -notin $done })
                Save-LibraryJson ([pscustomobject]@{ CheckedUtc = [DateTime]::UtcNow.ToString('o'); Libraries = @($reports) + $waiting + $missing }) $priorStatus
            }
        }
        if (-not $VerifyWrite) {
            $done = @($reports.Id)
            $waiting = @($priorLibraries | Where-Object { $_ -and $_.Id -in @($mappings.Id) -and $_.Id -notin $done })
            Save-LibraryJson ([pscustomobject]@{ CheckedUtc = [DateTime]::UtcNow.ToString('o'); Libraries = @($reports) + $waiting + $missing }) $priorStatus
        }
        if ($Once -or $VerifyWrite) { $reports + $missing; break }
        Clear-LibraryMemory
        $cyclePause = if (@($reports | Where-Object { $_.Status -in @('Scanning', 'Pending', 'Retrying', 'NeedsReview') }).Count -gt 0) { 15 } else { 30 }
        for ($i = 0; $i -lt $cyclePause -and -not (Test-Path -LiteralPath $stop); $i++) { Start-Sleep -Seconds 1 }
    }
}

if($LoadFunctionsOnly){return}
# .NET Framework allows 2 connections per host by default; transfer workers and the main loop
# share graph.microsoft.com and SharePoint. Set before the first request creates a ServicePoint.
[Net.ServicePointManager]::DefaultConnectionLimit=16
if($VerifyWrite -and -not $LibraryId){throw 'Specify -LibraryId when verifying write access; only that library receives a test file.'}
if($Authenticate){
    if($Enable -or $Disable -or $DiscoverOnly){throw '-Authenticate is only valid with a foreground check.'}
    $available=@(Get-SyncMappings | Where-Object Status -eq 'Discovered')
    if(-not $available.Count){throw 'No verified local mapping is available for Graph sign-in.'}
    $accounts=@(Add-LibraryListPaths @() @($available.Account))
    $tenants=@(Add-LibraryListPaths @() @($available.TenantId))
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
        $ErrorActionPreference='Stop'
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
if($Disable){Write-LibraryOperatorPause $DataRoot; Remove-ItemProperty $runKey -Name OneDriveMultiLibrarySync -ErrorAction SilentlyContinue; return}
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
    Set-CloudThrottleStore -Store $script:LibraryThrottleStore
    Invoke-LibrarySupervisor -Root $DataRoot -Once:$Once -VerifyWrite:$VerifyWrite -LibraryId $LibraryId -Watchers $watchers
} catch {
    # A hidden background PowerShell window otherwise loses its terminating
    # exception. Persist a compact fault record so the monitor can report the
    # real cause instead of only restarting a missing supervisor.
    Add-LibraryLogEntry (Join-Path $DataRoot 'supervisor-error.log') ('{0:u} {1}{2}{3}' -f [DateTime]::UtcNow,$_.Exception.Message,[Environment]::NewLine,$_.ScriptStackTrace)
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
