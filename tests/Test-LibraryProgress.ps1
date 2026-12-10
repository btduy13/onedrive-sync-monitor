param([string]$SourceRoot=(Split-Path -Parent $PSScriptRoot),[string]$TrayExePath='')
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
    # Test the current sources, not the committed exe: build to the temp folder unless an exe is given.
    if(-not $TrayExePath){
        New-Item -ItemType Directory -Force -Path $testRoot | Out-Null
        $TrayExePath=Join-Path $testRoot 'OneDriveSyncMonitorTray.exe'
        & (Join-Path $testSourceRoot 'Build-TrayApp.ps1') -OutputPath $TrayExePath 6>$null | Out-Null
    }
    $assembly=[Reflection.Assembly]::LoadFile($TrayExePath)
    $type=$assembly.GetType('DashboardForm',$true)
    $method=$type.GetMethod('StatusText',[Reflection.BindingFlags]'NonPublic,Static')
    $row=[Collections.Generic.Dictionary[string,object]]::new()
    $row['Status']='InProgress';$row['Stage']='Connecting';$row['LastProgressUtc']=[DateTime]::UtcNow.ToString('o')
    $fresh=$method.Invoke($null,@($row))
    $row['LastProgressUtc']=[DateTime]::UtcNow.AddMinutes(-6).ToString('o')
    $stale=$method.Invoke($null,@($row))
    Assert ($fresh -ne 'InProgress' -and $fresh -ne $stale) 'UI did not distinguish current/stalled progress.'

    Add-Type -AssemblyName System.Windows.Forms
    # The dashboard calls its probes and the batch hook on background threads, where a
    # PowerShell script block has no runspace: those delegates are plain C#.
    Add-Type -TypeDefinition @"
using System; using System.Collections.Generic; using System.Threading;
public static class ProgressHooks {
    public static Func<bool> Constant(bool value) { return () => value; }
    public static readonly List<string> Calls = new List<string>();
    public static readonly ManualResetEventSlim Gate = new ManualResetEventSlim(true);
    public static string Request(string action, string extra) { lock (Calls) Calls.Add(action + extra); Gate.Wait(); return null; }
    public static Func<string, string, string> RequestHook() { return Request; }
}
"@
    $instance=[Reflection.BindingFlags]'NonPublic,Instance'
    $refreshRunning=$type.GetField('refreshRunning',$instance)
    $refreshAgain=$type.GetField('refreshAgain',$instance)
    $stateLoading=$type.GetField('stateLoading',$instance)
    # Most steps below rewrite state.json and expect the next refresh to show it; the
    # two-minute reparse limit gets its own test at the end.
    $reparseInterval=$type.GetField('StateReparseInterval',[Reflection.BindingFlags]'NonPublic,Static')
    $reparseInterval.SetValue($null,[TimeSpan]::Zero)
    # Refreshes, and the state.json parse a refresh starts, run on background tasks: ask for
    # one and pump messages until both are applied.
    function Sync-Dashboard {
        $form.RefreshData()
        $watch=[Diagnostics.Stopwatch]::StartNew()
        do { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 10 }
        while(($refreshRunning.GetValue($form) -or $refreshAgain.GetValue($form) -or $stateLoading.GetValue($form)) -and $watch.Elapsed.TotalSeconds -lt 30)
        [Windows.Forms.Application]::DoEvents()
    }
    function Wait-Until([scriptblock]$Condition,[string]$Message) {
        $watch=[Diagnostics.Stopwatch]::StartNew()
        while(-not (& $Condition)){
            if($watch.Elapsed.TotalSeconds -gt 30){throw $Message}
            [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 10
        }
    }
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
    $form=$type.GetConstructors()[0].Invoke([object[]]@([string]$uiRoot,[ProgressHooks]::Constant($true),[ProgressHooks]::Constant($true),[ProgressHooks]::Constant($false),[Action]{}))
    try {
        $form.Show();Sync-Dashboard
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
        Sync-Dashboard
        Assert ($grid.Rows.Count -eq 61) 'Refresh did not pick up changed review files.'
        Assert ($grid.Rows[$grid.FirstDisplayedScrollingRowIndex].Tag -eq $firstTag) 'Refresh moved the first visible review row.'
        Assert ($grid.CurrentRow.Tag -eq 'dir\file31.dwg') 'Refresh moved the current review row.'
        Assert ((@(& $selectedPaths) -join ',') -eq 'dir\file11.dwg,dir\file13.dwg,dir\file31.dwg') 'Refresh changed which review files are selected.'

        Sync-Dashboard
        Assert ($grid.Rows[$grid.FirstDisplayedScrollingRowIndex].Tag -eq $firstTag -and @(& $selectedPaths).Count -eq 3) 'A second refresh lost the review view.'

        $grid.ClearSelection();$grid.Rows[5].Selected=$true
        [Windows.Forms.Application]::DoEvents()
        Assert ((& $button 'cloudInfoButton').Enabled -and (& $button 'openReviewLocal').Enabled) 'Single-file buttons not enabled for one file.'

        $requests=New-Object Collections.Generic.List[string]
        $recorder=[Func[string,string,string]]{param($action,$extra) $requests.Add($action+$extra);if($extra -like '*file13*'){'khong hop le'}else{$null}}
        $type.GetField('reviewRequest',$instance).SetValue($form,$recorder)
        # Sync probe: never read this machine's real Run key from a test.
        $probeField=$type.GetField('syncEnabledProbe',$instance)
        $probeField.SetValue($form,[Func[bool]]{$false})
        $inFlight=$type.GetField('inFlightReviews',[Reflection.BindingFlags]'NonPublic,Static').GetValue($null)
        $batch=[Collections.Generic.List[string]]::new()
        foreach($path in 'dir\file11.dwg','dir\file13.dwg','dir\file31.dwg'){$batch.Add($path)}
        $runBatch={param($action) $type.GetMethod('RunReviewRequests',$instance).Invoke($form,[object[]]@($action,'lib1',$batch,0,[Action[int]]{param($done)}))}
        [void]$inFlight.Add('lib1|dir\file11.dwg')
        $summary=& $runBatch 'ResolveCloud'
        Assert ($requests.Count -eq 3 -and @($requests | Where-Object {$_ -like 'ResolveCloud*-ConfirmDirection CloudToLocal*'}).Count -eq 3) 'Bulk resolve did not send one request per file.'
        Assert ($requests[0] -like '* -KeepSyncPaused' -and $requests[1] -like '* -KeepSyncPaused' -and $requests[2] -notlike '*KeepSyncPaused*') "KeepSyncPaused must go with every file of a batch but the last: $($requests -join ' | ')"
        Assert ($summary -match '^.{1,12} 2 file; 1 file .+: khong hop le.$') "Unexpected bulk summary: $summary"
        Assert ($inFlight.Count -eq 0) 'A finished batch left files marked as in progress.'
        $requests.Clear()
        [void](& $runBatch 'IgnorePath')
        Assert ($requests.Count -eq 3 -and @($requests | Where-Object {$_ -like '*ConfirmDirection*' -or $_ -like '*KeepSyncPaused*'}).Count -eq 0) 'Bulk ignore requests were wrong.'

        # Sync was on before the batch and the helpers left it off: the batch turns it on once.
        $script:probeCalls=0
        $probeField.SetValue($form,[Func[bool]]{$script:probeCalls++;$script:probeCalls -eq 1})
        $requests.Clear()
        [void](& $runBatch 'ResolveBoth')
        Assert ($requests.Count -eq 4 -and $requests[3] -eq 'StartSync') "Sync was not turned back on after the batch: $($requests -join ' | ')"
        $probeField.SetValue($form,[Func[bool]]{$false})

        # A file whose helper is still running cannot be picked for another action.
        $grid.ClearSelection();$grid.Rows[0].Selected=$true;$grid.Rows[1].Selected=$true
        $busyPath=[string]$grid.Rows[0].Tag
        [void]$inFlight.Add('lib1|'+$busyPath)
        try {
            $selection=@(& $selectedPaths)
            Assert ($selection.Count -eq 1 -and $selection[0] -eq $grid.Rows[1].Tag) "An in-progress file was offered for another action: $($selection -join ',')"
        } finally { [void]$inFlight.Remove('lib1|'+$busyPath) }

        # Selected files that disappear on refresh are not replaced by a neighbour.
        $gone=[string]$grid.Rows[3].Tag
        $remaining=@($grid.Rows | ForEach-Object {[string]$_.Tag} | Where-Object {$_ -ne $gone})
        $grid.ClearSelection();$grid.Rows[3].Selected=$true
        Write-UiState $remaining
        Sync-Dashboard
        Assert ($grid.Rows.Count -eq $remaining.Count -and $grid.SelectedRows.Count -eq 0) 'Refresh selected another file after the selected one was resolved.'

        # The real batch entry marks its files in flight before any helper runs, so they cannot
        # be picked again, and the tray cannot exit while they run.
        $probeField.SetValue($form,[ProgressHooks]::Constant($false))
        $type.GetField('reviewRequest',$instance).SetValue($form,[ProgressHooks]::RequestHook())
        $told=New-Object Collections.Generic.List[string]
        $type.GetField('tellHook',$instance).SetValue($form,[Action[string]]{param($text) $told.Add($text)})
        $batchPaths=[Collections.Generic.List[string]]::new()
        foreach($row in @($grid.Rows[0],$grid.Rows[1])){$batchPaths.Add([string]$row.Tag)}
        [ProgressHooks]::Gate.Reset()
        $type.GetMethod('RunReviewBatch',$instance).Invoke($form,[object[]]@('IgnorePath','lib1',$batchPaths))
        $inFlightNow=@($batchPaths | Where-Object {$inFlight.Contains('lib1|'+$_)}).Count
        $actions=$type.GetMethod('ActionsInFlight',[Reflection.BindingFlags]'NonPublic,Static').Invoke($null,@())
        Assert ($inFlightNow -eq 2 -and $actions -ge 2) "A running batch did not mark its files in flight ($inFlightNow, $actions)."
        Sync-Dashboard
        $grid.ClearSelection();$grid.Rows[0].Selected=$true;$grid.Rows[1].Selected=$true
        Assert (@(& $selectedPaths).Count -eq 0 -and $grid.Rows[0].DefaultCellStyle.ForeColor.Name -eq 'Gray') 'Files of a running batch were offered for another action.'

        # Closing the window mid-batch hides it; the batch finishes and reports.
        $type.GetField('askHook',$instance).SetValue($form,[Func[string,bool]]{param($text) $true})
        $form.Close();[Windows.Forms.Application]::DoEvents()
        Assert (-not $form.IsDisposed -and -not $form.Visible) 'Closing the dashboard mid-batch closed it instead of hiding it.'
        [ProgressHooks]::Gate.Set()
        Wait-Until {$told.Count -gt 0} 'The hidden batch never reported.'
        Assert ([ProgressHooks]::Calls.Count -eq 2 -and $inFlight.Count -eq 0 -and $told[0] -match ' 2 file\.$') "Hidden batch did not finish: $($told -join ' | ')"
        $form.Show()

        # An oversized status.json is skipped with a warning instead of being parsed.
        $statusPath=Join-Path $uiRoot 'libraries\status.json'
        $statusText=[IO.File]::ReadAllText($statusPath)
        $stream=[IO.File]::Open($statusPath,'Create');$stream.SetLength(51MB);$stream.Close()
        Sync-Dashboard
        $headline=$type.GetField('headline',$instance).GetValue($form)
        Assert ($headline.Text -like 'status.json*51 MB*' -and $grid.Rows.Count -gt 0) "Oversized status.json was not skipped: $($headline.Text)"
        [IO.File]::WriteAllText($statusPath,$statusText)

        # The size guard in ReadJsonValue keeps an oversized state.json from being parsed
        # (the limit is lowered so a small, valid file is "oversized").
        $limitField=$type.GetField('StateJsonSizeLimit',[Reflection.BindingFlags]'NonPublic,Static')
        $oldLimit=$limitField.GetValue($null)
        Write-UiState (1..200 | ForEach-Object {'big\file{0:000}.dwg' -f $_})
        $limitField.SetValue($null,[long]4096)
        try {
            $type.GetMethod('ForgetState',$instance).Invoke($form,@($null))
            Sync-Dashboard
            $reviewTitle=$type.GetField('reviewTitle',$instance).GetValue($form).Text
            Assert ($grid.Rows.Count -eq 0 -and $reviewTitle -like 'state.json*MB*') "Oversized state.json was parsed: $($grid.Rows.Count) rows, '$reviewTitle'"
        } finally { $limitField.SetValue($null,$oldLimit) }

        # The review list shows at most 1,000 rows (each row costs the UI thread), and a list
        # that did not change is not rebuilt.
        $reviewTitle=$type.GetField('reviewTitle',$instance).GetValue($form)
        $many=1..1500 | ForEach-Object {'many\file{0:0000}.dwg' -f $_}
        Write-UiState $many
        Sync-Dashboard
        Assert ($grid.Rows.Count -eq 1000 -and $reviewTitle.Text -like '*1?500*1?000*') "Review list not capped: $($grid.Rows.Count) rows, '$($reviewTitle.Text)'"
        $row=$grid.Rows[5]
        $type.GetMethod('ForgetState',$instance).Invoke($form,@('lib1'))
        Sync-Dashboard
        Assert ([object]::ReferenceEquals($row,$grid.Rows[5])) 'An unchanged review list was rebuilt.'

        # state.json (hundreds of MB on a big library) is never parsed by the refresh that feeds
        # the headline, at most every two minutes, and only while a tab shows it.
        $snapshot=$type.GetMethod('Collect',$instance).Invoke($form,@($type.GetMethod('NewSnapshot',$instance).Invoke($form,$null)))
        Assert ($null -eq $snapshot.GetType().GetField('State').GetValue($snapshot)) 'The headline refresh parsed state.json.'
        $reparseInterval.SetValue($null,[TimeSpan]::FromMinutes(2))
        try {
            Write-UiState ($many | Select-Object -First 10)
            Sync-Dashboard
            Assert ($grid.Rows.Count -eq 1000) 'state.json was parsed again within two minutes of the last parse.'
            $type.GetMethod('ForgetState',$instance).Invoke($form,@('lib1'))
            Sync-Dashboard
            Assert ($grid.Rows.Count -eq 10) 'A refresh after a manual action did not parse state.json again.'
        } finally { $reparseInterval.SetValue($null,[TimeSpan]::Zero) }
        $stateEntry=$type.GetField('stateEntry',$instance)
        $tabs=$type.GetField('tabs',$instance).GetValue($form)
        Assert ($null -ne $stateEntry.GetValue($form)) 'The review list has no parsed state.json.'
        $tabs.SelectedTab=$type.GetField('logTab',$instance).GetValue($form); Sync-Dashboard
        Assert ($null -eq $stateEntry.GetValue($form)) 'Parsed state.json kept while no tab shows it.'
        $tabs.SelectedIndex=0; Sync-Dashboard
        Assert ($grid.Rows.Count -eq 10 -and $null -ne $stateEntry.GetValue($form)) 'The review list was not read again when its tab came back.'
        $form.Hide(); [Windows.Forms.Application]::DoEvents()
        Assert ($null -eq $stateEntry.GetValue($form)) 'A hidden dashboard kept the parsed state.json.'
        $form.Show(); Sync-Dashboard
        $noReview=[IO.File]::ReadAllText($statusPath) -replace '"ReviewRequired":\s*\d+','"ReviewRequired":0'
        [IO.File]::WriteAllText($statusPath,$noReview)
        Sync-Dashboard
        Assert ($null -eq $stateEntry.GetValue($form)) 'state.json was parsed for a library with nothing to review.'

        # A hung helper is killed at its timeout and reported as an error.
        Set-Content -LiteralPath (Join-Path $uiRoot 'Manage-OneDriveSyncMonitorUi.ps1') -Value 'Start-Sleep -Seconds 60'
        $type.GetField('reviewTimeoutMs',$instance).SetValue($form,2000)
        $watch=[Diagnostics.Stopwatch]::StartNew()
        $timeoutError=$type.GetMethod('ExecuteReviewRequest',$instance).Invoke($form,[object[]]@('ResolveCloud',' -LibraryId "lib1"'))
        $watch.Stop()
        Assert ($timeoutError -like '*helper*' -and $watch.Elapsed.TotalSeconds -lt 20) "Hung helper not stopped at the timeout ($([int]$watch.Elapsed.TotalSeconds) s): $timeoutError"
    } finally { $form.Dispose() }
}
'PASS: progress published before Graph, aggregate recovery, preserved libraries/counters, review budget/rotation, UI stale indication, review list refresh and bulk actions, KeepSyncPaused/sync resume, in-flight exclusion, no neighbour reselection, oversized status.json, batch in flight through the real entry, hide on close mid-batch, state.json size guard, review list capped at 1,000 rows and not rebuilt when unchanged, state.json parsed off the headline refresh, at most every two minutes and only while shown, helper timeout (Desktop).'
