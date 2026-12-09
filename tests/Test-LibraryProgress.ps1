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

    Add-Type -AssemblyName System.Windows.Forms
    $instance=[Reflection.BindingFlags]'NonPublic,Instance'
    $uiRoot=Join-Path $testRoot 'ui'
    $sourceRoot=Join-Path $uiRoot 'source'
    New-Item -ItemType Directory -Force -Path $sourceRoot,(Join-Path $uiRoot 'libraries\lib1') | Out-Null
    function Write-UiState([string[]]$Paths) {
        $statePath=Join-Path $uiRoot 'libraries\lib1\state.json'
        ConvertTo-Json -Depth 4 @{Files=@{};PendingPaths=@();ReviewPaths=@($Paths);ReviewReasons=@{}} | Set-Content -Encoding UTF8 -LiteralPath $statePath
        (Get-Item -LiteralPath $statePath).LastWriteTimeUtc=[DateTime]::UtcNow.AddSeconds($script:uiStamp++)
    }
    $script:uiStamp=0
    $names=1..60 | ForEach-Object {'dir\file{0:00}.dwg' -f $_}
    Write-UiState $names
    ConvertTo-Json -Depth 4 @{Libraries=@(@{Id='lib1';Name='Test';Status='NeedsReview';SourceRoot=$sourceRoot;ReviewRequired=60;Pending=0;FilesTracked=0;CheckedUtc=[DateTime]::UtcNow.ToString('o')})} |
        Set-Content -Encoding UTF8 -LiteralPath (Join-Path $uiRoot 'libraries\status.json')
    $form=$type.GetConstructors()[0].Invoke([object[]]@([string]$uiRoot,[Func[bool]]{$true},[Func[bool]]{$true},[Func[bool]]{$false},[Action]{}))
    try {
        $form.Show();[Windows.Forms.Application]::DoEvents()
        $grid=$type.GetField('reviewGrid',$instance).GetValue($form)
        $compare=$type.GetField('compareText',$instance).GetValue($form)
        $button={param($name) $type.GetField($name,$instance).GetValue($form)}
        $selectedPaths={$type.GetMethod('SelectedReviewPaths',$instance).Invoke($form,@())}
        Assert ($grid.Rows.Count -eq 60) 'Review list did not load.'

        $grid.CurrentCell=$grid.Rows[30].Cells[0]
        foreach($index in 10,11,12){$grid.Rows[$index].Selected=$true}
        $grid.FirstDisplayedScrollingRowIndex=20
        $firstTag=$grid.Rows[$grid.FirstDisplayedScrollingRowIndex].Tag
        Assert ($firstTag -eq 'dir\file21.dwg') 'Test could not scroll the review list.'
        Assert (@(& $selectedPaths).Count -eq 4) 'Multi-select did not keep four selected files.'
        Assert (-not (& $button 'cloudInfoButton').Enabled -and -not (& $button 'openReviewLocal').Enabled) 'Single-file buttons stayed enabled for several files.'
        Assert ((& $button 'ignoreButton').Enabled -and $compare.Text -match '4') 'Bulk buttons or selection count missing.'

        Write-UiState (@('aaa\new-first.dwg')+($names | Where-Object {$_ -ne 'dir\file12.dwg'})+'zzz\new-last.dwg')
        $form.RefreshData();[Windows.Forms.Application]::DoEvents()
        Assert ($grid.Rows.Count -eq 61) 'Refresh did not pick up changed review files.'
        Assert ($grid.Rows[$grid.FirstDisplayedScrollingRowIndex].Tag -eq $firstTag) 'Refresh moved the first visible review row.'
        Assert ($grid.CurrentRow.Tag -eq 'dir\file31.dwg') 'Refresh moved the current review row.'
        Assert ((@(& $selectedPaths) -join ',') -eq 'dir\file11.dwg,dir\file13.dwg,dir\file31.dwg') 'Refresh changed which review files are selected.'

        $form.RefreshData();[Windows.Forms.Application]::DoEvents()
        Assert ($grid.Rows[$grid.FirstDisplayedScrollingRowIndex].Tag -eq $firstTag -and @(& $selectedPaths).Count -eq 3) 'A second refresh lost the review view.'

        $grid.ClearSelection();$grid.Rows[5].Selected=$true
        [Windows.Forms.Application]::DoEvents()
        Assert ((& $button 'cloudInfoButton').Enabled -and (& $button 'openReviewLocal').Enabled) 'Single-file buttons not enabled for one file.'

        $requests=New-Object Collections.Generic.List[string]
        $recorder=[Func[string,string,string]]{param($action,$extra) $requests.Add($action+$extra);if($extra -like '*file13*'){'khong hop le'}else{$null}}
        $type.GetField('reviewRequest',$instance).SetValue($form,$recorder)
        $batch=[Collections.Generic.List[string]]::new()
        foreach($path in 'dir\file11.dwg','dir\file13.dwg','dir\file31.dwg'){$batch.Add($path)}
        $runBatch={param($action) $type.GetMethod('RunReviewRequests',$instance).Invoke($form,[object[]]@($action,'lib1',$batch,0,[Action[int]]{param($done)}))}
        $summary=& $runBatch 'ResolveCloud'
        Assert ($requests.Count -eq 3 -and @($requests | Where-Object {$_ -like 'ResolveCloud*-ConfirmDirection CloudToLocal'}).Count -eq 3) 'Bulk resolve did not send one request per file.'
        Assert ($summary -match '^.{1,12} 2 file; 1 file .+: khong hop le.$') "Unexpected bulk summary: $summary"
        $requests.Clear()
        [void](& $runBatch 'IgnorePath')
        Assert ($requests.Count -eq 3 -and @($requests | Where-Object {$_ -like '*ConfirmDirection*'}).Count -eq 0) 'Bulk ignore requests were wrong.'
    } finally { $form.Dispose() }
}
'PASS: progress published before Graph, aggregate recovery, preserved libraries/counters, review budget/rotation, UI stale indication, review list refresh and bulk actions (Desktop).'
