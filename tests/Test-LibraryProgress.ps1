param([string]$SourceRoot=(Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference='Stop'
$testSourceRoot=$SourceRoot
. (Join-Path $SourceRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
function Assert($Condition,[string]$Message){if(-not $Condition){throw $Message}}
$testRoot=Join-Path $env:TEMP ('OdsmProgressTest-'+[guid]::NewGuid().ToString('N'))

& {
    Save-LibraryJson @{Libraries=@(@{Id='other';Status='Monitoring'},@{Id='test';Status='Blocked';Error='old'})} (Join-Path $testRoot 'status.json')
    function Get-LibraryUserIgnored {return @()}
    function Update-LibrarySyncOptions {}
    function Read-CloudState {
        return @{Files=@{a=@{}};PendingPaths=@('a');ReviewPaths=@('b');TransferDay='';LastTransferUtc='';LastTransferAction='';LastTransferPath=''}
    }
    function Resolve-SyncLibrary {
        $published=Get-Content (Join-Path $testRoot 'status.json') -Raw | ConvertFrom-Json
        $row=@($published.Libraries | Where-Object Id -eq test)[0]
        Assert ($row.Status -eq 'InProgress' -and $row.Stage -eq 'Connecting' -and $row.Error -eq '') 'Old error still shown during Graph call.'
        Assert ($row.Pending -eq 1 -and $row.ReviewRequired -eq 1) 'Progress counters lost.'
        Assert (@($published.Libraries | Where-Object Id -eq other).Count -eq 1) 'Another library disappeared.'
        throw 'simulated new Graph failure'
    }
    $mapping=[pscustomobject]@{Id='test';Name='Test';SourceRoot='C:\test';LibraryWebUrl='';Status='Discovered'}
    $report=Invoke-LibraryCycle -Mapping $mapping -Root $testRoot
    Assert ($report.Error -eq 'simulated new Graph failure') 'Failure was swallowed by progress reporting.'
    $published=Get-Content (Join-Path $testRoot 'status.json') -Raw | ConvertFrom-Json
    $row=@($published.Libraries | Where-Object Id -eq test)[0]
    Assert ($row.Status -eq 'Blocked' -and $row.Stage -eq 'Connecting') 'Failure did not publish the failed stage.'
    $report.Status='WriteVerified';$report.Error=''
    Publish-LibraryReport $report $testRoot
    $published=Get-Content (Join-Path $testRoot 'status.json') -Raw | ConvertFrom-Json
    Assert ((@($published.Libraries | Where-Object Id -eq test)[0]).Status -eq 'WriteVerified') 'Verification left aggregate Blocked.'
}
& {
    $script:LibraryReviewCursor=@{}
    $script:seen=@()
    function Resolve-CloudLocalFilePath {param($Config,$RelativePath);return $RelativePath}
    function Get-CloudLocalFileItemIfPresent {return $null}
    $state=@{ReviewPaths=@('a','b','c')}
    $callback={param($path);$script:seen+=@($path)}
    [void](Update-LibraryReviewPaths -Target @{} -State $state -Folder test -MaxPaths 1 -OnProgress $callback)
    [void](Update-LibraryReviewPaths -Target @{} -State $state -Folder test -MaxPaths 1 -OnProgress $callback)
    Assert (($script:seen -join ',') -eq 'a,b') 'Review rotation skipped or repeated items.'
    [void](Update-LibraryReviewPaths -Target @{} -State $state -Folder test -MaxSeconds 0 -OnProgress $callback)
    Assert ($script:seen.Count -eq 2 -and $script:LibraryReviewCursor.test -eq 2) 'Review budget did not yield before next item.'
}
if($PSVersionTable.PSEdition -eq 'Desktop'){
    $assembly=[Reflection.Assembly]::LoadFile((Join-Path $testSourceRoot 'OneDriveSyncMonitorTray.exe'))
    $type=$assembly.GetType('DashboardForm',$true)
    $method=$type.GetMethod('StatusText',[Reflection.BindingFlags]'NonPublic,Static')
    $row=[Collections.Generic.Dictionary[string,object]]::new()
    $row['Status']='InProgress';$row['Stage']='Connecting';$row['LastProgressUtc']=[DateTime]::UtcNow.ToString('o')
    $fresh=$method.Invoke($null,@($row))
    $row['LastProgressUtc']=[DateTime]::UtcNow.AddMinutes(-6).ToString('o')
    $stale=$method.Invoke($null,@($row))
    Assert ($fresh -ne 'InProgress' -and $fresh -ne $stale) 'UI did not distinguish current/stalled progress.'
}
'PASS: progress published before Graph, aggregate recovery, preserved libraries/counters, review budget/rotation, UI stale indication (Desktop).'
