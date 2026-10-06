[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][ValidateSet('SetPreference','SetWebhook','ClearWebhook','SetSyncOptions','TestAlert','StartSync','StopSync','SignIn','VerifyWrite','ResolveLocal','ResolveCloud','ResolveBoth','IgnorePath','UnignorePath','CloudInfo')][string]$Action,
    [ValidateSet('Email','AutoUpdate','SafeRecovery','ComputerName','HandoffMinutes','StallRestart')][string]$Name='Email',
    [string]$Value='',
    [string]$LibraryId='',
    [string]$RelativePath='',
    [ValidateSet('LocalToCloud','CloudToLocal','KeepBoth')][string]$ConfirmDirection='LocalToCloud'
)
$ErrorActionPreference='Stop'
# The dashboard reads redirected output as UTF-8 (cloud display names can be Vietnamese).
try{[Console]::OutputEncoding=[Text.Encoding]::UTF8}catch{}
$app=Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor'
$configPath=Join-Path $app 'config.json'
$sync=Join-Path $app 'MultiLibrarySync.ps1'
$monitor=Join-Path $app 'OneDriveSyncMonitor.ps1'
$libraries=Join-Path $app 'libraries'

function Save-Preference {
    param($Config)
    $temporary=Join-Path $app ('config.ui-'+[guid]::NewGuid().ToString('N')+'.tmp')
    try {
        $Config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $temporary -Encoding UTF8
        Move-Item -LiteralPath $temporary -Destination $configPath -Force
    } finally { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
}

function Test-ValidLibraryId {
    param([string]$Id,[switch]$AllowMissingConfig)
    if($Id -cnotmatch '^[a-f0-9]{24}$'){throw 'Choose a library from the dashboard.'}
    $folder=Join-Path $libraries $Id
    # Write verification resolves the library and creates config.json itself, so a library
    # that has never been read from the cloud can still be verified.
    if(-not $AllowMissingConfig -and -not(Test-Path -LiteralPath (Join-Path $folder 'config.json') -PathType Leaf)){throw 'Library configuration is missing. Sign in first and wait for one sync cycle.'}
    return $folder
}

function Suspend-SyncForInteractiveAction {
    $run=Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name OneDriveMultiLibrarySync -ErrorAction SilentlyContinue
    $script:resumeSync=[bool]$run.OneDriveMultiLibrarySync
    & $sync -Disable
    $mutexName='Local\OneDriveMultiLibrarySync-'+[Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $mutex=New-Object Threading.Mutex($false,$mutexName)
    try {
        $acquired=$false
        Write-Host 'Waiting for the current sync cycle to finish safely (up to 3 minutes)...'
        try{$acquired=$mutex.WaitOne(180000)}catch [Threading.AbandonedMutexException]{$acquired=$true}
        if(-not $acquired){throw 'The sync supervisor did not stop within 3 minutes. No manual transfer was started.'}
        $mutex.ReleaseMutex()
    } finally {$mutex.Dispose()}
}

if($Action -in @('SetPreference','SetWebhook','ClearWebhook','SetSyncOptions')){
    if(-not(Test-Path -LiteralPath $configPath -PathType Leaf)){throw 'Monitor configuration is missing.'}
    $config=Get-Content -LiteralPath $configPath -Raw | ConvertFrom-Json
    if($Action -eq 'SetSyncOptions'){
        # Sync tuning from the dashboard, sent as JSON on stdin (patterns contain $ and ~).
        $options=[Console]::In.ReadToEnd() | ConvertFrom-Json
        $ranges=@{HandoffMinutes=@(1,240);TransferThreads=@(1,8);EndOfDayHour=@(0,23)}
        foreach($key in $ranges.Keys){
            $number=0
            if(-not [int]::TryParse([string]$options.$key,[ref]$number) -or $number -lt $ranges[$key][0] -or $number -gt $ranges[$key][1]){throw ("$key must be "+$ranges[$key][0]+'-'+$ranges[$key][1]+'.')}
            $config | Add-Member -NotePropertyName $key -NotePropertyValue $number -Force
        }
        foreach($key in @('ExcludedPatterns','EndOfDayExtensions','PriorityExtensions')){
            $items=@(([string]$options.$key) -split '[,;]' | ForEach-Object {$_.Trim()} | Where-Object {$_})
            foreach($item in $items){if($item -notmatch '^[\w.$~*?\- ]{1,40}$'){throw "Invalid file pattern in ${key}: $item"}}
            $config | Add-Member -NotePropertyName $key -NotePropertyValue ($items -join ', ') -Force
        }
    } elseif($Action -eq 'SetPreference'){
        if($Name -eq 'HandoffMinutes'){
            $minutes=0
            if(-not [int]::TryParse($Value,[ref]$minutes) -or $minutes -lt 1 -or $minutes -gt 240){throw 'OneDrive wait time must be 1-240 minutes.'}
            $config | Add-Member -NotePropertyName HandoffMinutes -NotePropertyValue $minutes -Force
        } elseif($Name -eq 'ComputerName'){
            if($Value -notmatch '^[\p{L}\p{N}_.-]{1,64}$'){throw 'Machine label must be 1-64 letters, numbers, dots, hyphens or underscores.'}
            $config | Add-Member -NotePropertyName ComputerName -NotePropertyValue $Value -Force
        } else {
            if($Value -notin @('true','false')){throw 'Expected true or false.'}
            $property=@{Email='NotifyItEmailEnabled';AutoUpdate='AutoUpdateEnabled';SafeRecovery='SafeRecoveryEnabled';StallRestart='StallRestartEnabled'}[$Name]
            $config | Add-Member -NotePropertyName $property -NotePropertyValue ([bool]::Parse($Value)) -Force
        }
    } elseif($Action -eq 'SetWebhook'){
        $plain=[Console]::In.ReadLine()
        $uri=$null
        if([string]::IsNullOrWhiteSpace($plain) -or $plain -match '\s' -or
           -not [Uri]::TryCreate($plain,[UriKind]::Absolute,[ref]$uri) -or
           $uri.Scheme -ne 'https' -or $uri.UserInfo -or -not $uri.Host){throw 'Paste one complete HTTPS Power Automate webhook URL.'}
        $secure=ConvertTo-SecureString -String $plain -AsPlainText -Force
        $protected=$secure | ConvertFrom-SecureString
        $config | Add-Member -NotePropertyName WebhookUrlProtected -NotePropertyValue $protected -Force
        if($config.PSObject.Properties['WebhookUrl']){$config.PSObject.Properties.Remove('WebhookUrl')}
        $plain=$null
    } else {
        $config | Add-Member -NotePropertyName WebhookUrlProtected -NotePropertyValue '' -Force
        if($config.PSObject.Properties['WebhookUrl']){$config.PSObject.Properties.Remove('WebhookUrl')}
    }
    Save-Preference $config
    Write-Host 'Setting saved for this Windows account.'
    return
}

if($Action -eq 'TestAlert'){
    & $monitor -TestAlert
    if($null -ne $LASTEXITCODE -and $LASTEXITCODE -ne 0){throw 'Test alert failed; inspect monitor.log.'}
    return
}
if($Action -in @('IgnorePath','UnignorePath')){
    # The supervisor reads ignored.json each cycle and drops ignored paths from its own
    # state, so the UI never rewrites state.json while the supervisor may be saving it.
    $folder=Test-ValidLibraryId $LibraryId
    if([string]::IsNullOrWhiteSpace($RelativePath)){throw 'Select one file.'}
    $ignoredPath=Join-Path $folder 'ignored.json'
    # Windows PowerShell 5.1 emits a parsed JSON array as one pipeline object, so
    # enumerate it with foreach instead of wrapping it in @().
    $list=New-Object 'System.Collections.Generic.List[string]'
    if(Test-Path -LiteralPath $ignoredPath -PathType Leaf){
        foreach($entry in (ConvertFrom-Json -InputObject (Get-Content -LiteralPath $ignoredPath -Raw))){
            if($entry -is [string] -and $entry -and -not($list -icontains $entry)){$list.Add($entry)}
        }
    }
    if($Action -eq 'IgnorePath'){if(-not($list -icontains $RelativePath)){$list.Add($RelativePath)}}
    else{[void]$list.RemoveAll([Predicate[string]]{param($x) $x -ieq $RelativePath})}
    $temporary=Join-Path $folder ('ignored-'+[guid]::NewGuid().ToString('N')+'.tmp')
    try {
        ConvertTo-Json -InputObject ([string[]]$list.ToArray()) | Set-Content -LiteralPath $temporary -Encoding UTF8
        Move-Item -LiteralPath $temporary -Destination $ignoredPath -Force
    } finally { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
    Write-Host $(if($Action -eq 'IgnorePath'){'Ignored: '+$RelativePath}else{'No longer ignored: '+$RelativePath})
    return
}

if($Action -eq 'CloudInfo'){
    # Read-only metadata lookup for the comparison panel; no sync pause and no transfer.
    $folder=Test-ValidLibraryId $LibraryId
    if([string]::IsNullOrWhiteSpace($RelativePath)){throw 'Select one file.'}
    . $sync -LoadFunctionsOnly
    . (Join-Path $app 'OneDriveCloudBackup.ps1') -LoadFunctionsOnly -StatePath (Join-Path $folder 'state.json')
    $target=Get-Content -LiteralPath (Join-Path $folder 'config.json') -Raw | ConvertFrom-Json
    Connect-CloudGraph -Config $target -UseCachedAuthentication
    $item=Get-RemoteItem -DriveId $target.DriveId -RelativePath $RelativePath
    if($null -eq $item){[pscustomobject]@{Exists=$false} | ConvertTo-Json -Compress; return}
    [pscustomobject]@{Exists=$true;Size=[long]$item.size;LastModifiedUtc=[string]$item.lastModifiedDateTime;
        ModifiedBy=[string]$item.lastModifiedBy.user.displayName;WebUrl=[string]$item.webUrl} | ConvertTo-Json -Compress
    return
}

if($Action -eq 'StartSync'){& $sync -Enable;return}
if($Action -eq 'StopSync'){& $sync -Disable;return}

if($Action -in @('SignIn','VerifyWrite','ResolveLocal','ResolveCloud','ResolveBoth')){
    $requestedLibraryId=$LibraryId
    $requestedRelativePath=$RelativePath
    $requestedAction=$Action
    if($Action -ne 'SignIn'){$folder=Test-ValidLibraryId $LibraryId -AllowMissingConfig:($Action -eq 'VerifyWrite')}
    if($Action -in @('ResolveLocal','ResolveCloud','ResolveBoth')){
        if([string]::IsNullOrWhiteSpace($RelativePath)){throw 'Select one pending file.'}
        if(($Action -eq 'ResolveLocal' -and $ConfirmDirection -ne 'LocalToCloud') -or
           ($Action -eq 'ResolveCloud' -and $ConfirmDirection -ne 'CloudToLocal') -or
           ($Action -eq 'ResolveBoth' -and $ConfirmDirection -ne 'KeepBoth')){throw 'Direction confirmation does not match the action.'}
    }
    $script:resumeSync=$false
    try {
        Suspend-SyncForInteractiveAction
        if($Action -eq 'SignIn'){& $sync -Authenticate -Once | Out-Host;return}
        if($Action -eq 'VerifyWrite'){& $sync -Authenticate -VerifyWrite -LibraryId $requestedLibraryId | Out-Host;return}
        . $sync -LoadFunctionsOnly
        . (Join-Path $app 'OneDriveCloudBackup.ps1') -LoadFunctionsOnly -StatePath (Join-Path $folder 'state.json')
        $mapping=@(Get-SyncMappings | Where-Object { $_.Id -eq $requestedLibraryId -and $_.Status -eq 'Discovered' })
        if($mapping.Count -ne 1){throw 'The local/cloud library mapping is no longer verified.'}
        $target=Get-Content -LiteralPath (Join-Path $folder 'config.json') -Raw | ConvertFrom-Json
        $resolved=Resolve-SyncLibrary $mapping[0]
        if($target.DriveId -ne $resolved.DriveId -or $target.SourceRoot -ine $resolved.SourceRoot){throw 'Configured target no longer matches the discovered library.'}
        $permission=Get-Content -LiteralPath (Join-Path $folder 'permission.json') -Raw | ConvertFrom-Json
        if($permission.DriveId -ne $target.DriveId -or $permission.Account -ine $target.Account){throw 'Write permission for this library has not been verified.'}
        $state=Read-CloudState
        if($requestedRelativePath -notin @($state.PendingPaths) -and $requestedRelativePath -notin @($state.ReviewPaths)){
            throw 'The file is no longer pending or awaiting review. Refresh the dashboard.'
        }
        $full=Resolve-CloudLocalFilePath -Config $target -RelativePath $requestedRelativePath
        Confirm-CloudLocalParentPath -Config $target -FullPath $full
        Connect-CloudGraph -Config $target -UseCachedAuthentication
        if($requestedAction -in @('ResolveLocal','ResolveBoth') -and -not (Get-RemoteItem -DriveId $target.DriveId -RelativePath $requestedRelativePath)){
            throw 'Cloud file is absent. Use automatic create-only sync, not manual overwrite.'
        }
        if($requestedAction -eq 'ResolveBoth'){
            # Keep both: move the local copy aside under a dated name, then take the
            # cloud copy at the original path. The renamed copy is queued as a new file
            # and uploaded by the normal create-only path, so neither version is lost.
            $localItem=Get-CloudLocalFileItemIfPresent -LiteralPath $full
            if($null -eq $localItem -or $localItem.PSIsContainer -or -not(Test-LocalContentPresent -Item $localItem)){throw 'Keep both requires a locally available file.'}
            $leaf=Split-Path -Leaf $requestedRelativePath
            $parentRelative=Split-Path -Parent $requestedRelativePath
            $stem=[IO.Path]::GetFileNameWithoutExtension($leaf); $extension=[IO.Path]::GetExtension($leaf)
            $stamp=(Get-Date).ToString('yyyy-MM-dd HHmm')
            # "ban may" (local copy) with Vietnamese diacritics; scripts stay ASCII for PowerShell 5.1.
            $copyLabel='b'+[char]0x1EA3+'n m'+[char]0x00E1+'y'
            $copyLeaf=$stem+' ('+$copyLabel+' '+$stamp+')'+$extension
            $suffix=2
            while($true){
                $copyRelative=if($parentRelative){Join-Path $parentRelative $copyLeaf}else{$copyLeaf}
                $copyFull=Resolve-CloudLocalFilePath -Config $target -RelativePath $copyRelative
                if(-not(Test-Path -LiteralPath $copyFull) -and -not(Get-RemoteItem -DriveId $target.DriveId -RelativePath $copyRelative)){break}
                $copyLeaf=$stem+' ('+$copyLabel+' '+$stamp+' '+$suffix+')'+$extension; $suffix++
            }
            [IO.File]::Move($full,$copyFull)
            Write-Host ('Local copy kept as: '+$copyRelative)
            try {
                $result=Invoke-CloudPathRepair -Config $target -RelativePath $requestedRelativePath -ResolveWith Cloud
                if($result.Failed){throw ($result.Errors -join '; ')}
            } catch {
                # Put the local copy back if the cloud copy could not be taken.
                if(-not(Test-Path -LiteralPath $full)){[IO.File]::Move($copyFull,$full)}
                throw
            }
            $state=Read-CloudState
            $state.PendingPaths=@(@($copyRelative)+@($state.PendingPaths | Where-Object {$_ -ne $copyRelative}))
            Save-CloudState $state
            Write-Host ('Manual action completed: kept both for '+$requestedRelativePath)
            return
        }
        $direction=if($requestedAction -eq 'ResolveLocal'){'Local'}else{'Cloud'}
        $result=Invoke-CloudPathRepair -Config $target -RelativePath $requestedRelativePath -ResolveWith $direction
        if($result.Failed){throw ($result.Errors -join '; ')}
        Write-Host ('Manual action completed: '+$direction+' for '+$requestedRelativePath)
    } finally {
        if($script:resumeSync){& $sync -Enable}
    }
    return
}
