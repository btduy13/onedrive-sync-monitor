param([string]$SourceRoot=(Split-Path -Parent $PSScriptRoot),[string]$TrayExePath='')
$ErrorActionPreference='Stop'
# Dashboard side of 1.8.0: the ForceSyncNow/UpdateNow helper actions, the forced-sync panel,
# button enablement, the headline for every library status, stop-file ownership, the direction
# guard and the settings tab. Everything runs against a temp install folder: helpers run as
# child processes with LOCALAPPDATA pointing there, from a copy whose Run key and supervisor
# mutex are renamed, so no regression can touch the real install, Run entry or supervisor.
function Assert($Condition,[string]$Message){if(-not $Condition){throw $Message}}
function V([string]$Text){[regex]::Unescape($Text)}
if($PSVersionTable.PSEdition -ne 'Desktop'){'SKIP: Windows PowerShell only.';return}

$testRoot=Join-Path $env:TEMP ('OdsmForcedTest-'+[guid]::NewGuid().ToString('N'))
$appRoot=Join-Path $testRoot 'OneDriveSyncMonitor'
$libraries=Join-Path $appRoot 'libraries'
New-Item -ItemType Directory -Force -Path $libraries | Out-Null
$utf8=New-Object Text.UTF8Encoding($false)
function Write-Json([string]$Path,$Value){[IO.File]::WriteAllText($Path,(ConvertTo-Json -Depth 6 -InputObject $Value),$utf8)}
function Read-Json([string]$Path){[IO.File]::ReadAllText($Path,[Text.Encoding]::UTF8) | ConvertFrom-Json}

# Sandboxed helper copy.
$testKey='HKCU:\Software\OdsmDashboardTest-'+[guid]::NewGuid().ToString('N')
$helperText=[IO.File]::ReadAllText((Join-Path $SourceRoot 'Manage-OneDriveSyncMonitorUi.ps1'))
foreach($pair in @(@("`$runKey='HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'","`$runKey='$testKey'"),
                   @("'Local\OneDriveMultiLibrarySync-'","'Local\OdsmDashboardTestSupervisor-'"),
                   @("'Local\OneDriveSyncMonitorSettings-'","'Local\OdsmDashboardTestSettings-'"))){
    Assert (([regex]::Matches($helperText,[regex]::Escape($pair[0]))).Count -eq 1) "Cannot sandbox the helper: $($pair[0]) not found once."
    $helperText=$helperText.Replace($pair[0],$pair[1])
}
$helper=Join-Path $appRoot 'Manage-OneDriveSyncMonitorUi.ps1'
[IO.File]::WriteAllText($helper,$helperText,$utf8)
# Fake supervisor and monitor: record calls; run as a long-lived process when started with -Serve.
$syncLog=Join-Path $testRoot 'sync-calls.log'
@"
param([switch]`$Enable,[switch]`$Disable,[switch]`$LoadFunctionsOnly,[switch]`$Serve,[Parameter(ValueFromRemainingArguments=`$true)]`$Rest)
if(`$Serve){Start-Sleep -Seconds 120;return}
if(`$LoadFunctionsOnly){return}
Add-Content -LiteralPath '$syncLog' -Value (`$(if(`$Enable){'Enable'}elseif(`$Disable){'Disable'}else{'Other'}))
`$stop=Join-Path '$libraries' 'supervisor.stop'
if(`$Disable){Set-Content -LiteralPath `$stop -Value ('operator '+[DateTime]::UtcNow.ToString('o'))}
if(`$Enable){Remove-Item -LiteralPath `$stop -ErrorAction SilentlyContinue}
"@ | Set-Content -LiteralPath (Join-Path $appRoot 'MultiLibrarySync.ps1') -Encoding ASCII
'param([switch]$Serve) if($Serve){Start-Sleep -Seconds 120}' | Set-Content -LiteralPath (Join-Path $appRoot 'OneDriveSyncMonitor.ps1') -Encoding ASCII
Write-Json (Join-Path $appRoot 'config.json') ([ordered]@{NotifyItEmailEnabled=$true;ForcedSyncTime='06:15'})
# Today's 06:15 run is handled (as the supervisor's first start after the due time records it),
# so a missing forced record does not make the headline depend on the time the test runs.
$vietnamToday=[TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow,[TimeZoneInfo]::FindSystemTimeZoneById('SE Asia Standard Time')).ToString('yyyyMMdd')
Write-Json (Join-Path $libraries 'forced-sync-schedule.json') @{LastScheduledRunId="$vietnamToday-0615"}
Write-Json (Join-Path $appRoot 'version.json') @{version='1.8.0'}
$libraryId='0123456789abcdef01234567'
New-Item -ItemType Directory -Force -Path (Join-Path $libraries $libraryId) | Out-Null
Write-Json (Join-Path $libraries "$libraryId\config.json") @{DriveId='d';SourceRoot='C:\none'}

$realLocalAppData=$env:LOCALAPPDATA
$served=@()
function Invoke-Helper([string[]]$Arguments){
    Assert ($env:LOCALAPPDATA -eq $testRoot) 'Refusing to run the helper outside the test folder.'
    $ErrorActionPreference='Continue' # stderr of a refused helper is the expected output
    $output=& powershell -NoProfile -ExecutionPolicy Bypass -File $helper @Arguments 2>&1 | ForEach-Object {"$_"}
    [pscustomobject]@{Code=$LASTEXITCODE;Text=($output -join "`n")}
}
function Start-Served([string]$Script){
    $process=Start-Process powershell -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',('"'+$Script+'"'),'-Serve') -WindowStyle Hidden -PassThru
    $script:served+=$process
    # Wait until WMI shows its command line.
    $watch=[Diagnostics.Stopwatch]::StartNew()
    while($watch.Elapsed.TotalSeconds -lt 20 -and -not @(Get-CimInstance Win32_Process -Filter "ProcessId=$($process.Id)" | Where-Object {[string]$_.CommandLine -like "*$Script*"}).Count){Start-Sleep -Milliseconds 200}
    return $process
}
function Write-Forced($Record){Write-Json (Join-Path $libraries 'forced-sync.json') $Record}
function New-Run([string]$Status,[int]$HeartbeatMinutes=0){
    $now=[DateTime]::UtcNow
    [ordered]@{RunId='20261211-0500';Trigger='Schedule';DueLocal='2026-12-11T05:00:00';StartedUtc=$now.AddMinutes(-40).ToString('o')
        FinishedUtc=$(if($Status -eq 'Running'){''}else{$now.ToString('o')});DeadlineUtc=$now.AddMinutes(100).ToString('o')
        HeartbeatUtc=$now.AddMinutes(-$HeartbeatMinutes).ToString('o');Status=$Status;Stage=$(if($Status -eq 'Running'){'Transfers'}else{'Done'})
        CurrentLibrary=$(if($Status -eq 'Running'){'Drawings'}else{''});OneDriveRunning=$true
        Libraries=@([ordered]@{Id=$libraryId;Name='Drawings';Status=$(if($Status -eq 'Completed'){'Completed'}else{'Incomplete'});CloudChanges=12;LocalSwept=4000;Pulled=3;Pushed=1;Verified=4
            WaitingForOneDrive=0;Stuck=0;Review=0;Pending=0;Error=''})
        Summary='All libraries drained, swept and transferred.'}
}

try {
    $env:LOCALAPPDATA=$testRoot

    # ---- Helper: ForceSyncNow / UpdateNow --------------------------------------------
    $request=Join-Path $libraries 'forced-sync.request'
    $first=Invoke-Helper @('-Action','ForceSyncNow')
    Assert ($first.Code -eq 0 -and (Test-Path -LiteralPath $request)) "ForceSyncNow did not write its request: $($first.Text)"
    $body=Read-Json $request
    Assert ($body.RequestedBy -eq 'dashboard' -and $body.RequestedUtc) 'Request file has the wrong shape.'
    Assert (@($first.Text -split "`n").Count -eq 1 -and $first.Text -like 'Forced sync requested.*supervisor is not running*') "Unexpected ForceSyncNow line: $($first.Text)"
    Assert (-not (Test-Path -LiteralPath (Join-Path $libraries 'supervisor.stop')) -and -not (Test-Path -LiteralPath $syncLog)) 'ForceSyncNow paused sync.'
    $again=Invoke-Helper @('-Action','ForceSyncNow')
    Assert ($again.Code -eq 0 -and $again.Text -like "*already requested at $($body.RequestedUtc)*" -and (Read-Json $request).RequestedUtc -eq $body.RequestedUtc) "ForceSyncNow is not idempotent: $($again.Text)"
    Assert (@(Get-ChildItem -LiteralPath $libraries -Filter '*.tmp').Count -eq 0) 'A temp file was left behind.'
    Set-Content -LiteralPath (Join-Path $libraries 'supervisor.stop') -Value ('operator '+[DateTime]::UtcNow.ToString('o'))
    $paused=Invoke-Helper @('-Action','ForceSyncNow')
    Assert ($paused.Text -like '*Sync is paused*') "A paused sync was not reported: $($paused.Text)"
    Remove-Item -LiteralPath (Join-Path $libraries 'supervisor.stop'),$request
    [void](Start-Served (Join-Path $appRoot 'MultiLibrarySync.ps1'))
    $served1=Invoke-Helper @('-Action','ForceSyncNow')
    Assert ($served1.Text -like '*next sync cycle*') "A running supervisor was not recognised: $($served1.Text)"
    Remove-Item -LiteralPath $request

    $updateRequest=Join-Path $appRoot 'update.request'
    $update=Invoke-Helper @('-Action','UpdateNow')
    Assert ($update.Code -eq 0 -and (Read-Json $updateRequest).RequestedUtc -and $update.Text -like 'Update requested.*monitor is not running*') "UpdateNow failed: $($update.Text)"
    $stamp=(Read-Json $updateRequest).RequestedUtc
    Assert ((Invoke-Helper @('-Action','UpdateNow')).Text -like '*already requested*' -and (Read-Json $updateRequest).RequestedUtc -eq $stamp) 'UpdateNow is not idempotent.'
    Remove-Item -LiteralPath $updateRequest
    [void](Start-Served (Join-Path $appRoot 'OneDriveSyncMonitor.ps1'))
    Assert ((Invoke-Helper @('-Action','UpdateNow')).Text -like '*installs it at its next cycle*') 'A running monitor was not recognised.'
    Remove-Item -LiteralPath $updateRequest
    Write-Forced (New-Run 'Running')
    Assert ((Invoke-Helper @('-Action','UpdateNow')).Text -like '*forced sync is running*') 'UpdateNow did not say it waits for the forced sync.'
    Remove-Item -LiteralPath $updateRequest

    # ---- Helper: refusals and the direction guard --------------------------------------
    $resolve=@('-Action','ResolveCloud','-LibraryId',$libraryId,'-RelativePath','a\b.dwg')
    # ResolveLocal is the one the old default direction (LocalToCloud) let through unconfirmed.
    $noDirection=Invoke-Helper @('-Action','ResolveLocal','-LibraryId',$libraryId,'-RelativePath','a\b.dwg')
    Assert ($noDirection.Code -ne 0 -and $noDirection.Text -like '*Direction confirmation does not match*') "A resolve without a direction ran: $($noDirection.Text)"
    $wrongDirection=Invoke-Helper ($resolve+@('-ConfirmDirection','LocalToCloud'))
    Assert ($wrongDirection.Text -like '*Direction confirmation does not match*') 'A mismatched direction was accepted.'
    $busy=Invoke-Helper ($resolve+@('-ConfirmDirection','CloudToLocal'))
    Assert ($busy.Code -ne 0 -and $busy.Text -like '*Sync is busy: a forced sync is running*') "A manual action was not refused during a forced sync: $($busy.Text)"
    Assert (-not (Test-Path -LiteralPath (Join-Path $libraries 'supervisor.stop')) -and -not (Test-Path -LiteralPath $syncLog)) 'A refused action still paused sync.'
    # A record that says Running, live or with a stale heartbeat, refuses a new forced sync request.
    foreach($heartbeatMinutes in 0,20){
        Write-Forced (New-Run 'Running' $heartbeatMinutes)
        $refused=Invoke-Helper @('-Action','ForceSyncNow')
        Assert ($refused.Code -ne 0 -and $refused.Text -like '*A forced sync is already running*' -and -not (Test-Path -LiteralPath $request)) "ForceSyncNow was accepted while the record says Running ($heartbeatMinutes min): $($refused.Text)"
    }
    Remove-Item -LiteralPath (Join-Path $libraries 'forced-sync.json')

    # ---- Helper: settings through the preference mechanism, under the settings lock ----
    $config=Join-Path $appRoot 'config.json'
    Assert ((Invoke-Helper @('-Action','SetPreference','-Name','ForcedSyncTime','-Value','06:30')).Code -eq 0 -and (Read-Json $config).ForcedSyncTime -eq '06:30') 'ForcedSyncTime was not saved.'
    Assert ((Invoke-Helper @('-Action','SetPreference','-Name','ForcedSync','-Value','false')).Code -eq 0 -and (Read-Json $config).ForcedSyncEnabled -eq $false) 'ForcedSyncEnabled was not saved.'
    $badTime=Invoke-Helper @('-Action','SetPreference','-Name','ForcedSyncTime','-Value','25:00')
    Assert ($badTime.Code -ne 0 -and (Read-Json $config).ForcedSyncTime -eq '06:30') 'An invalid time was saved.'
    # The sandboxed helper's own settings mutex: a real settings save on this machine cannot block the test.
    $settingsLock=[Threading.Mutex]::new($false,'Local\OdsmDashboardTestSettings-'+[Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
    Assert ($settingsLock.WaitOne(10000)) 'The test settings mutex is held by another process.'
    try { $locked=Invoke-Helper @('-Action','SetPreference','-Name','ForcedSync','-Value','true') }
    finally { $settingsLock.ReleaseMutex(); $settingsLock.Dispose() }
    Assert ($locked.Code -ne 0 -and $locked.Text -like '*Another settings change*' -and (Read-Json $config).ForcedSyncEnabled -eq $false) 'A settings write ran without the settings lock.'
    # config.json is replaced in place (File.Replace), never deleted then moved, so a reader never
    # finds it missing. File.Replace keeps the old file's named streams; delete-then-move loses them.
    Set-Content -LiteralPath $config -Stream 'replace-probe' -Value 'kept'
    Assert ((Invoke-Helper @('-Action','SetPreference','-Name','ForcedSync','-Value','true')).Code -eq 0 -and (Read-Json $config).ForcedSyncEnabled -eq $true) 'ForcedSyncEnabled was not saved.'
    $probe=Get-Content -LiteralPath $config -Stream 'replace-probe' -ErrorAction SilentlyContinue
    Assert ($probe -eq 'kept' -and @(Get-ChildItem -LiteralPath $appRoot -Filter '*.tmp').Count -eq 0) 'config.json was deleted and re-created instead of replaced in place.'
    Write-Json $config ([ordered]@{NotifyItEmailEnabled=$true;ForcedSyncTime='06:15'})

    # ---- Helper functions: stop-file ownership and forced-sync freshness --------------
    $ast=[Management.Automation.Language.Parser]::ParseFile($helper,[ref]$null,[ref]$null)
    foreach($name in 'Read-LibraryJson','Write-AtomicText','Read-StopRequest','Enter-InteractivePause','Resume-SyncAfterInteractiveAction','Test-ForcedSyncActive'){
        $definition=$ast.Find({param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name},$true)
        Assert $definition "Helper function $name is missing."
        . ([scriptblock]::Create($definition.Extent.Text))
    }
    $sync=Join-Path $appRoot 'MultiLibrarySync.ps1'
    $stopPath=Join-Path $libraries 'supervisor.stop'
    $runKey=$testKey
    New-Item -Path $runKey -Force | Out-Null
    function Set-Stop($Text){if($null -eq $Text){Remove-Item -LiteralPath $stopPath -ErrorAction SilentlyContinue}else{Set-Content -LiteralPath $stopPath -Value $Text}}
    function Get-Stop{if(Test-Path -LiteralPath $stopPath){([IO.File]::ReadAllText($stopPath)).Trim()}else{$null}}
    Remove-Item -LiteralPath $syncLog -ErrorAction SilentlyContinue

    Set-ItemProperty -Path $runKey -Name OneDriveMultiLibrarySync -Value 'x'
    Set-Stop $null
    $resume=Enter-InteractivePause -RunEntryPresent $true -Owner 4242
    Assert ($resume -and (Get-Stop) -match '^interactive 4242 \d{4}-\d\d-\d\dT' -and -not (Get-ItemProperty $runKey).OneDriveMultiLibrarySync) "Pause was not written as interactive with its owner: $(Get-Stop)"
    $owned=Get-Stop
    Assert (-not (Enter-InteractivePause -RunEntryPresent $false -Owner 4242) -and (Get-Stop) -like 'interactive 4242 *') 'The next file of a batch changed the pause owner.'
    $operator='operator 2026-12-10T01:00:00.0000000Z'
    Set-Stop $operator
    Assert (-not (Enter-InteractivePause -RunEntryPresent $false -Owner 4242) -and (Get-Stop) -eq $operator) 'An operator pause was taken over.'
    Set-Stop ('interactive '+$PID+' 2026-12-10T01:00:00Z')
    Assert (-not (Enter-InteractivePause -RunEntryPresent $false -Owner 777) -and (Get-Stop) -like "interactive $PID *") 'A pause owned by a live process was taken over.'
    $gone=Start-Process cmd -ArgumentList '/c','exit' -WindowStyle Hidden -PassThru; $gone.WaitForExit()
    Set-Stop ('interactive '+$gone.Id+' 2026-12-10T01:00:00Z')
    Assert ((Enter-InteractivePause -RunEntryPresent $false -Owner 777) -and (Get-Stop) -like 'interactive 777 *') 'An abandoned pause was not adopted.'
    Assert (-not (Test-Path -LiteralPath $syncLog)) 'An interactive pause went through -Disable (operator pause).'
    Set-Stop $null
    Assert (-not (Enter-InteractivePause -RunEntryPresent $false -Owner 4242) -and (Get-Content -LiteralPath $syncLog) -eq 'Disable') 'Sync that was off must be paused as an operator pause.'
    Set-Stop $null
    # The end of an action resumes its own pause, never one the operator made meanwhile.
    Remove-Item -LiteralPath $syncLog
    $interactiveMutex=$null; $resumeSync=$true
    Set-Stop $operator; Resume-SyncAfterInteractiveAction -KeepPaused $false
    Assert ((Get-Stop) -eq $operator -and -not (Test-Path -LiteralPath $syncLog)) 'Finishing an action lifted an operator pause.'
    Set-Stop ('interactive 4242 '+[DateTime]::UtcNow.ToString('o')); Resume-SyncAfterInteractiveAction -KeepPaused $false
    Assert (-not (Get-Stop) -and (Get-Content -LiteralPath $syncLog) -contains 'Enable') 'Finishing an action did not lift its own pause.'
    Remove-Item -LiteralPath $syncLog

    $libraries=$libraries # Test-ForcedSyncActive reads forced-sync.json from $libraries
    Write-Forced (New-Run 'Running'); Assert (Test-ForcedSyncActive) 'A fresh forced run was not active.'
    Write-Forced (New-Run 'Running' 10); Assert (-not (Test-ForcedSyncActive)) 'A forced run without a heartbeat for 10 minutes was active.'
    $late=New-Run 'Running'; $late.DeadlineUtc=[DateTime]::UtcNow.AddMinutes(-1).ToString('o'); Write-Forced $late
    Assert (-not (Test-ForcedSyncActive)) 'A forced run past its deadline was active.'
    Write-Forced (New-Run 'Completed'); Assert (-not (Test-ForcedSyncActive)) 'A finished forced run was active.'
    [IO.File]::WriteAllText((Join-Path $libraries 'forced-sync.json'),'{"Status":"Runn')
    Assert (-not (Test-ForcedSyncActive)) 'A half-written record was active.'
    Remove-Item -LiteralPath (Join-Path $libraries 'forced-sync.json')

    # ---- Tray assembly ------------------------------------------------------------------
    if(-not $TrayExePath){
        $TrayExePath=Join-Path $testRoot 'OneDriveSyncMonitorTray.exe'
        & (Join-Path $SourceRoot 'Build-TrayApp.ps1') -OutputPath $TrayExePath 6>$null | Out-Null
    }
    $assembly=[Reflection.Assembly]::LoadFile($TrayExePath)
    $type=$assembly.GetType('DashboardForm',$true)
    $trayType=$assembly.GetType('TrayApplicationContext',$true)
    $instance=[Reflection.BindingFlags]'NonPublic,Instance'
    $static=[Reflection.BindingFlags]'NonPublic,Static'
    Add-Type -AssemblyName System.Windows.Forms,System.Drawing
    Add-Type -TypeDefinition @"
using System;
public static class ForcedHooks {
    public static volatile bool Supervisor = true;
    public static Func<bool> Constant(bool value) { return () => value; }
    public static Func<bool> SupervisorProbe() { return () => Supervisor; }
}
"@

    # Tray exit: refused while helpers run; a pause this process owns is lifted on exit.
    $inFlight=$type.GetField('inFlightReviews',$static).GetValue($null)
    $prepareExit={param($ownerId) $trayType.GetMethod('PrepareExit',$static).Invoke($null,[object[]]@([string]$appRoot,[int]$ownerId))}
    Remove-Item -LiteralPath $syncLog -ErrorAction SilentlyContinue
    Set-Stop ('interactive '+$PID+' '+[DateTime]::UtcNow.ToString('o'))
    [void]$inFlight.Add($libraryId+'|a.dwg')
    try { $refusal=& $prepareExit $PID } finally { [void]$inFlight.Remove($libraryId+'|a.dwg') }
    Start-Sleep -Seconds 3
    Assert ($refusal -and (Get-Stop) -like "interactive $PID *" -and -not (Test-Path -LiteralPath $syncLog)) "Exit was not refused while a file was in flight: $refusal"
    Set-Stop ('interactive 4242 '+[DateTime]::UtcNow.ToString('o'))
    Assert ($null -eq (& $prepareExit $PID)) 'Exit was refused with nothing in flight.'
    Set-Stop $operator
    Assert ($null -eq (& $prepareExit $PID)) 'Exit was refused with nothing in flight.'
    Start-Sleep -Seconds 3
    Assert ((Get-Stop) -eq $operator -and -not (Test-Path -LiteralPath $syncLog)) 'Exit lifted a pause it does not own.'
    Set-Stop ('interactive '+$PID+' '+[DateTime]::UtcNow.ToString('o'))
    Assert ($null -eq (& $prepareExit $PID)) 'Exit refused.'
    $watch=[Diagnostics.Stopwatch]::StartNew()
    while((Get-Stop) -and $watch.Elapsed.TotalSeconds -lt 60){Start-Sleep -Milliseconds 200}
    Assert (-not (Get-Stop) -and (Get-Content -LiteralPath $syncLog) -contains 'Enable') 'Exit did not resume the pause it owned.'

    # The end of a dashboard batch turns sync back on, unless the operator paused it meanwhile.
    $batchForm=[Runtime.Serialization.FormatterServices]::GetUninitializedObject($type)
    [GC]::SuppressFinalize($batchForm) # never constructed: its finalizer must not run
    $type.GetField('installPath',$instance).SetValue($batchForm,[string]$appRoot)
    $batchCalls=New-Object Collections.Generic.List[string]
    $type.GetField('reviewRequest',$instance).SetValue($batchForm,[Func[string,string,string]]{param($action,$extra) $batchCalls.Add($action); $null})
    $probeCalls=0
    $type.GetField('syncEnabledProbe',$instance).SetValue($batchForm,[Func[bool]]{$script:probeCalls++; $script:probeCalls -eq 1})
    $runBatch={$type.GetMethod('RunReviewRequests',$instance).Invoke($batchForm,[object[]]@('ResolveCloud',$libraryId,[Collections.Generic.List[string]]@('a.dwg','b.dwg'),0,[Action[int]]{param($done)}))}
    Set-Stop $operator; [void](& $runBatch)
    Assert ($batchCalls -notcontains 'StartSync') 'A batch lifted an operator pause made while it ran.'
    $batchCalls.Clear(); $probeCalls=0
    Set-Stop ('interactive '+$PID+' '+[DateTime]::UtcNow.ToString('o')); [void](& $runBatch)
    Assert ($batchCalls[-1] -eq 'StartSync' -and $batchCalls.Count -eq 3) "A batch did not lift its own pause: $($batchCalls -join ',')"
    Set-Stop $null

    # Direction sent by the dashboard for each action.
    foreach($pair in @(@('ResolveLocal','LocalToCloud'),@('ResolveCloud','CloudToLocal'),@('ResolveBoth','KeepBoth'))){
        $arguments=$type.GetMethod('ReviewRequestArgs',$static,$null,[Type[]]@([string],[string],[string],[bool]),$null).Invoke($null,[object[]]@($pair[0],$libraryId,'a.dwg',$false))
        Assert ($arguments -like "* -ConfirmDirection $($pair[1]) -OwnerProcessId $PID") "Wrong request for $($pair[0]): $arguments"
    }

    # The helper's refusal of a second forced sync reaches the operator in Vietnamese.
    $helperError=$type.GetMethod('HelperError',$static).Invoke($null,@("Manage-OneDriveSyncMonitorUi.ps1 : $($refused.Text)"))
    Assert ($helperError -like ((V '\u0110\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c \u0111ang ch\u1ea1y')+'*')) "ForceSyncNow refusal not translated: $helperError"

    # ---- Dashboard -----------------------------------------------------------------------
    $statusPath=Join-Path $libraries 'status.json'
    function Write-Libraries($Rows){Write-Json $statusPath @{Libraries=$Rows}}
    function New-Library([string]$Status){[ordered]@{Id=$libraryId;Name='Drawings';Status=$Status;SourceRoot=$testRoot;ReviewRequired=$(if($Status -eq 'NeedsReview'){1}else{0})
        Pending=0;FilesTracked=10;CheckedUtc=[DateTime]::UtcNow.ToString('o');LastProgressUtc=[DateTime]::UtcNow.ToString('o');InitialScanComplete=$true}}
    Write-Libraries @((New-Library 'Monitoring'))
    $form=$type.GetConstructors()[0].Invoke([object[]]@([string]$appRoot,[ForcedHooks]::Constant($true),[ForcedHooks]::SupervisorProbe(),[ForcedHooks]::Constant($true),[Action]{}))
    try {
        $field={param($name) $type.GetField($name,$instance).GetValue($form)}
        $told=New-Object Collections.Generic.List[string]
        $type.GetField('tellHook',$instance).SetValue($form,[Action[string]]{param($text) $told.Add($text)})
        $answer=$true
        $asked=New-Object Collections.Generic.List[string]
        $type.GetField('askHook',$instance).SetValue($form,[Func[string,bool]]{param($text) $asked.Add($text); $answer})
        $refreshRunning=$type.GetField('refreshRunning',$instance); $refreshAgain=$type.GetField('refreshAgain',$instance); $stateLoading=$type.GetField('stateLoading',$instance)
        function Sync-Dashboard {
            $form.RefreshData()
            $watch=[Diagnostics.Stopwatch]::StartNew()
            do { [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 10 }
            while(($refreshRunning.GetValue($form) -or $refreshAgain.GetValue($form) -or $stateLoading.GetValue($form)) -and $watch.Elapsed.TotalSeconds -lt 30)
            [Windows.Forms.Application]::DoEvents()
        }
        function Wait-Until([scriptblock]$Condition,[string]$Message){
            $watch=[Diagnostics.Stopwatch]::StartNew()
            while(-not (& $Condition)){ if($watch.Elapsed.TotalSeconds -gt 60){throw $Message}; [Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 20 }
            Sync-Dashboard
        }
        $color={param($r,$g,$b) [Drawing.Color]::FromArgb($r,$g,$b).ToArgb()}
        $ok=& $color 19 116 73; $warn=& $color 161 105 14; $bad=& $color 185 45 45; $info=& $color 30 90 160
        $headGood=& $color 150 236 188; $headInfo=& $color 192 215 240; $headAttention=& $color 255 208 140; $headBad=& $color 255 150 150
        $headline=& $field 'headline'
        $panel={ $lines=foreach($name in 'forcedTitle','forcedDetail','forcedLibraries','forcedNext','updateLine'){ $label=& $field $name; if($label.Visible){$label.Text} }; $lines -join "`n" }
        $title=& $field 'forcedTitle'; $libraryLine=& $field 'forcedLibraries'; $next=& $field 'forcedNext'; $updateLine=& $field 'updateLine'
        $forceButton=& $field 'forceNowButton'; $updateButton=& $field 'updateNowButton'
        $form.Show(); Sync-Dashboard

        # Absent record.
        Assert ($title.Text -eq (V '\u0110\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c: ch\u01b0a c\u00f3 l\u1ea7n ch\u1ea1y n\u00e0o') -and $title.ForeColor.ToArgb() -eq $warn) "Absent record: $($title.Text)"
        Assert ($forceButton.Enabled -and $updateButton.Enabled) 'Buttons disabled with nothing pending.'
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "Healthy library without a forced run was not green: $($headline.Text)"
        $dumpAbsent=& $panel

        # Running, fresh.
        $running=New-Run 'Running'; $running.Stage='Settle'
        Write-Forced $running; Sync-Dashboard
        Assert ($title.Text -like ((V '\u0110\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c: \u0110ang ch\u1ea1y')+'*') -and $title.ForeColor.ToArgb() -eq $info) "Running: $($title.Text)"
        $detail=(& $field 'forcedDetail').Text
        Assert ($detail -like ('*'+(V 'Ch\u1edd OneDrive \u00e1p d\u1ee5ng n\u1ed1t thay \u0111\u1ed5i')+'*Drawings*')) "Running detail: $detail"
        Assert (-not $forceButton.Enabled -and $headline.ForeColor.ToArgb() -eq $headInfo) 'A running forced sync left the button enabled or the headline not blue.'
        $running.Stage='CloudChanges'; Write-Forced $running; Sync-Dashboard
        $dumpRunning=& $panel
        # Running, but the heartbeat stopped.
        Write-Forced (New-Run 'Running' 20); Sync-Dashboard
        Assert ($title.Text -like ('*'+(V 'M\u1ea5t t\u00edn hi\u1ec7u')+'*') -and $title.ForeColor.ToArgb() -eq $bad -and $headline.ForeColor.ToArgb() -eq $headBad -and $forceButton.Enabled) "Lost run: $($title.Text) / $($headline.Text)"

        # Completed.
        Write-Forced (New-Run 'Completed'); Sync-Dashboard
        Assert ($title.Text -like ((V '\u0110\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c: Ho\u00e0n t\u1ea5t \u00b7 Theo l\u1ecbch \u00b7 h\u1ea1n 2026-12-11 05:00')+'*') -and $title.ForeColor.ToArgb() -eq $ok) "Completed: $($title.Text)"
        Assert ($libraryLine.Text -like 'Drawings: *12*4?000*' -and $libraryLine.ForeColor.ToArgb() -ne $warn) "Library numbers: $($libraryLine.Text)"
        Assert ((& $field 'forcedDetail').Text -eq 'All libraries drained, swept and transferred.') 'Summary not shown as written.'
        Assert ($headline.ForeColor.ToArgb() -eq $headGood -and $headline.Text -eq (V 'M\u1ecdi th\u1ee9 \u0111\u00e3 \u0111\u1ed3ng b\u1ed9')) "Completed run with healthy libraries: $($headline.Text)"
        $dumpCompleted=& $panel

        # A half-written record keeps the last good one.
        [IO.File]::WriteAllText((Join-Path $libraries 'forced-sync.json'),'{"RunId":"20261212-0500","Status":"Fai')
        Sync-Dashboard
        Assert ($title.Text -like ('*'+(V 'Ho\u00e0n t\u1ea5t')+'*') -and $title.ForeColor.ToArgb() -eq $ok) "Half-written record replaced the last good one: $($title.Text)"

        # Incomplete, Failed ("missed" written as is), unknown status and unknown values.
        $incomplete=New-Run 'Incomplete'; $incomplete.Summary='paused by the operator'
        $incomplete.Libraries[0].CloudNotApplied=3; $incomplete.Libraries[0].NotAppliedPaths=@('Projects\A\plan.dwg','Projects\B\x.pdf'); $incomplete.Libraries[0].Failed=2
        Write-Forced $incomplete; Sync-Dashboard
        Assert ($title.Text -like ('*'+(V 'Ch\u01b0a ho\u00e0n t\u1ea5t')+'*') -and $title.ForeColor.ToArgb() -eq $warn -and $headline.ForeColor.ToArgb() -eq $headAttention) "Incomplete: $($title.Text) / $($headline.Text)"
        # Cloud changes older than 24 hours no longer hold a run Incomplete, but are shown (contract 7).
        $stale=New-Run 'Completed'; $stale.Libraries[0].StaleAwaiting=7; $stale.Libraries[0].NotAppliedPaths=@('Projects\Old\a.dwg')
        Write-Forced $stale; Sync-Dashboard
        Assert ($libraryLine.Text -like ('*7 '+(V 'thay \u0111\u1ed5i tr\u00ean cloud qu\u00e1 24 gi\u1edd ch\u01b0a v\u1ec1 m\u00e1y')+'*') -and $libraryLine.ForeColor.ToArgb() -eq $warn) "StaleAwaiting not shown: $($libraryLine.Text)"
        Assert (($form.GetType().GetField('forcedTips',$instance).GetValue($form)).GetToolTip($libraryLine) -like '*Projects\Old\a.dwg*') 'Stale awaiting paths not listed.'
        Write-Forced $incomplete; Sync-Dashboard
        Assert ($libraryLine.Text -like ('*'+(V 'Thay \u0111\u1ed5i tr\u00ean cloud OneDrive ch\u01b0a t\u1ea3i v\u1ec1: 3')+'*') -and $libraryLine.Text -like '* 2*') "CloudNotApplied/Failed not shown: $($libraryLine.Text)"
        Assert (($form.GetType().GetField('forcedTips',$instance).GetValue($form)).GetToolTip($libraryLine) -like '*Projects\A\plan.dwg*Projects\B\x.pdf*') 'NotAppliedPaths not listed.'
        $failed=New-Run 'Failed'; $failed.Summary='missed'; Write-Forced $failed; Sync-Dashboard
        Assert ($title.Text -like ('*'+(V 'Th\u1ea5t b\u1ea1i')+'*') -and $title.ForeColor.ToArgb() -eq $bad -and (& $field 'forcedDetail').Text -eq 'missed' -and $headline.ForeColor.ToArgb() -eq $headAttention) "Failed: $($title.Text)"
        $future=New-Run 'Completed'; $future.Status='Throttled'; $future.Trigger='Webhook'; $future.Libraries[0].Remove('Pulled'); $future.Libraries[0].Status='Partial'; $future.Extra='new'
        Write-Forced $future; Sync-Dashboard
        $unknown=V 'Ch\u01b0a r\u00f5'
        Assert ($title.Text -like "*: $unknown * $unknown *" -and $title.ForeColor.ToArgb() -eq $warn) "Unknown status/trigger: $($title.Text)"
        Assert ($libraryLine.Text -like "Drawings: $unknown *$unknown*" -and $libraryLine.ForeColor.ToArgb() -eq $warn -and $headline.ForeColor.ToArgb() -ne $headGood) "Unknown library values: $($libraryLine.Text)"
        $completedOldShape=New-Run 'Completed'; $completedOldShape.DueLocal='soon'; Write-Forced $completedOldShape; Sync-Dashboard
        Assert ($title.Text -like "*$unknown*" -and $title.ForeColor.ToArgb() -eq $warn) 'An unreadable due time left a Completed title green.'

        # Next run from config.
        Write-Forced (New-Run 'Completed')
        Write-Json $config ([ordered]@{ForcedSyncEnabled=$false}); Sync-Dashboard
        Assert ($next.Text -like ('*'+(V '\u0111ang t\u1eaft')) -and $next.ForeColor.ToArgb() -eq $warn) "Disabled schedule: $($next.Text)"
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "A schedule turned off on purpose changed the headline: $($headline.Text)"
        Write-Json $config ([ordered]@{ForcedSyncTime='25:99'}); Sync-Dashboard
        Assert ($next.Text -like "*$unknown*" -and $next.ForeColor.ToArgb() -eq $warn -and $headline.ForeColor.ToArgb() -eq $headAttention) "Invalid time: $($next.Text) / $($headline.Text)"
        Write-Json $config ([ordered]@{ForcedSyncTime='00:00';ForcedSyncTimeZone='UTC'}); Sync-Dashboard
        Assert ($next.Text -like ((V 'L\u1ea7n t\u1edbi: ')+[DateTime]::UtcNow.Date.AddDays(1).ToString('dd/MM')+' 00:00*') -and $next.ForeColor.ToArgb() -ne $warn) "Next run after today's run: $($next.Text)"
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "Today's run done, but the headline is not green: $($headline.Text)"
        Remove-Item -LiteralPath (Join-Path $libraries 'forced-sync.json')
        Write-Json $config ([ordered]@{ForcedSyncTime='00:00';ForcedSyncTimeZone='UTC';ForcedSyncCatchUpHours=0}); Sync-Dashboard
        Assert ($next.Text -like ((V 'H\u00f4m nay ch\u01b0a ch\u1ea1y')+'*') -and $next.ForeColor.ToArgb() -eq $warn) "Missed run: $($next.Text)"
        $lateHeadline=V '\u0110\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c h\u00f4m nay ch\u01b0a ch\u1ea1y \u0111\u00fang l\u1ecbch'
        Assert ($headline.ForeColor.ToArgb() -eq $headAttention -and $headline.Text -like "$lateHeadline*") "A missed forced run left the headline: $($headline.Text)"
        # Due a minute ago, catch-up window open: the supervisor must start it within 3 hours (contract 4).
        $dueUtc=[DateTime]::UtcNow.AddMinutes(-1)
        if($dueUtc.Date -eq [DateTime]::UtcNow.Date){
            Write-Json $config ([ordered]@{ForcedSyncTime=$dueUtc.ToString('HH:mm');ForcedSyncTimeZone='UTC'}); Sync-Dashboard
            Assert ($next.Text -like ('*'+(V 'ph\u1ea3i b\u1eaft \u0111\u1ea7u tr\u01b0\u1edbc ')+$dueUtc.AddHours(3).ToString('HH:mm')+'*') -and $next.ForeColor.ToArgb() -eq $warn -and $headline.Text -like "$lateHeadline*") "Run due, not started: $($next.Text) / $($headline.Text)"
        }
        # The supervisor's first start after the due time marks the day handled without a run: not missed.
        Write-Json (Join-Path $libraries 'forced-sync-schedule.json') @{LastScheduledRunId=([DateTime]::UtcNow.ToString('yyyyMMdd')+'-0000')}
        Write-Json $config ([ordered]@{ForcedSyncTime='00:00';ForcedSyncTimeZone='UTC';ForcedSyncCatchUpHours=0}); Sync-Dashboard
        Assert ($next.ForeColor.ToArgb() -ne $warn -and $headline.ForeColor.ToArgb() -eq $headGood) "A day the supervisor skipped was shown as missed: $($next.Text) / $($headline.Text)"
        Write-Json (Join-Path $libraries 'forced-sync-schedule.json') @{LastScheduledRunId="$vietnamToday-0615"}
        Write-Json $config ([ordered]@{NotifyItEmailEnabled=$true;ForcedSyncTime='06:15'})

        # Update state.
        Assert ($updateLine.Text -like "*1.8.0*$unknown*" -and $updateLine.ForeColor.ToArgb() -eq $warn) "Missing update-status.json: $($updateLine.Text)"
        $updateStatus=Join-Path $appRoot 'update-status.json'
        $now=[DateTime]::UtcNow.ToString('o')
        Write-Json $updateStatus ([ordered]@{CheckedUtc=$now;AttemptUtc=$now;Trigger='Schedule';CurrentVersion='1.8.0';TargetVersion='1.8.0';Result='UpToDate';Detail='No newer release.'}); Sync-Dashboard
        Assert ($updateLine.Text -like ((V 'Phi\u00ean b\u1ea3n 1.8.0 \u00b7 C\u1eadp nh\u1eadt: \u0110\u00e3 l\u00e0 b\u1ea3n m\u1edbi nh\u1ea5t')+'*No newer release.*') -and $updateLine.ForeColor.ToArgb() -eq $ok) "UpToDate: $($updateLine.Text)"
        $dumpCompleted=(@($dumpCompleted.Split("`n")[0..3])+(& $panel).Split("`n")[-1]) -join "`n"
        Write-Json $updateStatus ([ordered]@{AttemptUtc=$now;CurrentVersion='1.8.0';TargetVersion='1.8.1';Result='Updating';Detail=''}); Sync-Dashboard
        Assert (-not $updateButton.Enabled -and $updateLine.ForeColor.ToArgb() -eq $info -and $updateLine.Text -like '*1.8.1*') "Updating: $($updateLine.Text)"
        Write-Json $updateStatus ([ordered]@{AttemptUtc=$now;CurrentVersion='1.8.0';TargetVersion='1.8.1';Result='Failed';Detail='Rolled back: new monitor did not start.'}); Sync-Dashboard
        Assert ($updateButton.Enabled -and $updateLine.ForeColor.ToArgb() -eq $bad -and $updateLine.Text -like '*Rolled back*') "Failed update: $($updateLine.Text)"
        Write-Json $updateStatus ([ordered]@{AttemptUtc=$now;CurrentVersion='1.8.0';Result='Staged'}); Sync-Dashboard
        Assert ($updateLine.Text -like "*$unknown*" -and $updateLine.ForeColor.ToArgb() -eq $warn) "Unknown update result: $($updateLine.Text)"
        [IO.File]::WriteAllText($updateStatus,'{"Result":"Upd'); Sync-Dashboard
        Assert ($updateLine.Text -like "*$unknown*" -and $updateLine.ForeColor.ToArgb() -eq $warn) 'Half-written update-status.json did not keep the last good record.'

        # The buttons: confirmation, helper off the UI thread, disabled while the request waits.
        $answer=$false
        $type.GetMethod('ForceSyncNow',$instance).Invoke($form,@())
        Sync-Dashboard
        Assert ($asked.Count -eq 1 -and -not (Test-Path -LiteralPath $request) -and $forceButton.Enabled) 'A declined forced sync still ran.'
        $answer=$true; $told.Clear()
        $type.GetMethod('ForceSyncNow',$instance).Invoke($form,@())
        Wait-Until {$told.Count -gt 0} 'ForceSyncNow never reported.'
        Assert ((Test-Path -LiteralPath $request) -and -not $forceButton.Enabled -and $told[0] -like ((V '\u0110\u00e3 g\u1eedi y\u00eau c\u1ea7u \u0111\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c.')+'*')) "ForceSyncNow from the dashboard: $($told -join ' | ')"
        Remove-Item -LiteralPath $updateStatus
        $told.Clear()
        $type.GetMethod('UpdateNow',$instance).Invoke($form,@())
        Wait-Until {$told.Count -gt 0} 'UpdateNow never reported.'
        Assert ((Test-Path -LiteralPath $updateRequest) -and -not $updateButton.Enabled) "UpdateNow from the dashboard: $($told -join ' | ')"
        Remove-Item -LiteralPath $request,$updateRequest
        Sync-Dashboard
        Assert ($forceButton.Enabled -and $updateButton.Enabled) 'Buttons stayed disabled after the requests were picked up.'

        # Manual actions are refused at once during a forced sync.
        Write-Forced (New-Run 'Running'); Sync-Dashboard; $told.Clear()
        $type.GetMethod('RunVisibleAction',$instance).Invoke($form,[object[]]@('SignIn',$null,$null))
        Assert ($told.Count -eq 1 -and $told[0] -like ((V '\u0110ang \u0111\u1ed3ng b\u1ed9 \u00e9p bu\u1ed9c')+'*')) 'A manual action was not refused during a forced sync.'
        Remove-Item -LiteralPath (Join-Path $libraries 'forced-sync.json')

        # Headline for every library status the supervisor publishes, plus unknown and malformed.
        $engine=[IO.File]::ReadAllText((Join-Path $SourceRoot 'MultiLibrarySync.ps1'))
        # forced-sync.json has its own status words (Running, Incomplete, Failed); only status.json values need a headline.
        $engine=[regex]::Replace($engine,'(?s)\nfunction [\w-]*LibraryForced\w* \{.*?\n\}','')
        $published=@([regex]::Matches($engine,"(?i)\bstatus\s*=\s*'(\w+)'") | ForEach-Object {$_.Groups[1].Value})
        $workStatus=[regex]::Match($engine,'(?s)function Get-LibraryWorkStatus \{.*?\n\}').Value
        $published+=@([regex]::Matches($workStatus,"return '(\w+)'") | ForEach-Object {$_.Groups[1].Value})
        $expected=[ordered]@{Monitoring=$headGood;InProgress=$headInfo;Scanning=$headInfo;Pending=$headInfo;Discovered=$headInfo;WriteVerified=$headInfo
            Retrying=$headAttention;ReadVerified_WriteNotVerified=$headAttention;NeedsReview=$headAttention
            Blocked=$headBad;MappingMissing=$headBad;BaselineRequired=$headBad;MappingConflict=$headBad;SourceUnavailable=$headBad;MappingUnverified=$headBad
            FutureStatus=$headAttention}
        foreach($status in ($published | Sort-Object -Unique)){Assert ($expected.Contains($status)) "Status '$status' published by MultiLibrarySync.ps1 has no expected headline."}
        foreach($status in $expected.Keys){
            Write-Libraries @((New-Library $status)); Sync-Dashboard
            Assert ($headline.ForeColor.ToArgb() -eq $expected[$status]) "Headline for $status is '$($headline.Text)'."
        }
        foreach($case in @(@{Name='zero libraries';Value=@()},@{Name='Libraries as a string';Value='oops'},@{Name='a number row';Value=@(42)})){
            Write-Json $statusPath @{Libraries=$case.Value}; Sync-Dashboard
            Assert ($headline.ForeColor.ToArgb() -eq $headAttention) "Headline for $($case.Name) is '$($headline.Text)'."
        }
        Write-Json $statusPath @{Libraries=@{Id='x'}}; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -ne $headGood) 'An object where the list should be was green.'

        # A status.json that stays unreadable, or is old, does not keep the last (green) headline;
        # one torn read while the supervisor writes does.
        Write-Libraries @((New-Library 'Monitoring')); Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "Healthy library: $($headline.Text)"
        $torn='{"Libraries":[{"Id":"'+$libraryId+'","Status":"Blocked"'
        [IO.File]::WriteAllText($statusPath,$torn); Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "One torn status.json read changed the headline: $($headline.Text)"
        Sync-Dashboard; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headAttention -and $headline.Text -like '*status.json*') "status.json unreadable three times in a row: $($headline.Text)"
        Write-Libraries @((New-Library 'Monitoring')); Sync-Dashboard
        [IO.File]::WriteAllText($statusPath,$torn); (Get-Item -LiteralPath $statusPath).LastWriteTimeUtc=[DateTime]::UtcNow.AddHours(-3); Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headAttention) "An unreadable status.json 3 hours old kept the headline: $($headline.Text)"
        Write-Libraries @((New-Library 'Monitoring')); Sync-Dashboard

        # The monitor's state.json: Critical is red with its message; Warning, or no update for
        # 5 minutes, is amber; a half-written file keeps the last good one.
        $monitorState=Join-Path $appRoot 'state.json'
        $critical=@{Status='Critical';Issues=@(@{Code='Process.Stopped';Severity='Critical';Message='OneDrive.exe is not running.'})}
        Write-Json $monitorState $critical; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headBad -and $headline.Text -like '*OneDrive.exe is not running.*') "Monitor Critical: $($headline.Text)"
        [IO.File]::WriteAllText($monitorState,'{"Status":"Heal'); Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headBad) "A half-written monitor state.json dropped the Critical issue: $($headline.Text)"
        Write-Json $monitorState @{Status='Warning';Issues=@(@{Code='Account.DiagnosticsStale';Severity='Warning';Message='OneDrive diagnostics have not changed for 45 minutes.'})}; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headAttention -and $headline.Text -like '*diagnostics have not changed*') "Monitor Warning: $($headline.Text)"
        Write-Json $monitorState @{Status='Healthy';Issues=@()}; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "Healthy monitor: $($headline.Text)"
        Write-Json $monitorState $critical; (Get-Item -LiteralPath $monitorState).LastWriteTimeUtc=[DateTime]::UtcNow.AddMinutes(-10); Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headAttention) "Monitor state.json 10 minutes old: $($headline.Text)"
        Remove-Item -LiteralPath $monitorState; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headGood) "No monitor state.json: $($headline.Text)"
        # A monitor state.json that was never readable and is two hours old is not green.
        [IO.File]::WriteAllText($monitorState,'{"Status":"Heal'); (Get-Item -LiteralPath $monitorState).LastWriteTimeUtc=[DateTime]::UtcNow.AddHours(-2); Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headAttention) "An unreadable two-hour-old monitor state.json: $($headline.Text)"
        Remove-Item -LiteralPath $monitorState; Sync-Dashboard

        # The pause button follows the stop file, not the process.
        Write-Libraries @((New-Library 'Monitoring'))
        $pauseButton=& $field 'pauseButton'
        Set-Stop $operator; Sync-Dashboard
        Assert ($pauseButton.Text -eq (V 'S\u1ebd d\u1eebng sau chu k\u1ef3 hi\u1ec7n t\u1ea1i') -and $headline.ForeColor.ToArgb() -eq $headAttention) "Pause requested, supervisor finishing: $($pauseButton.Text)"
        [ForcedHooks]::Supervisor=$false; Sync-Dashboard
        Assert ($pauseButton.Text -eq (V 'Ti\u1ebfp t\u1ee5c \u0111\u1ed3ng b\u1ed9') -and $headline.ForeColor.ToArgb() -eq $headAttention) "Paused: $($pauseButton.Text)"
        Set-Stop $null; Sync-Dashboard
        Assert ($headline.ForeColor.ToArgb() -eq $headBad) 'A stopped supervisor without a pause was not red.'
        [ForcedHooks]::Supervisor=$true

        # Settings: inputs are filled on tab entry and after a save, never under unsaved edits.
        $tabs=& $field 'tabs'; $settingsTab=& $field 'settingsTab'
        $tabs.SelectedTab=$settingsTab; Sync-Dashboard
        $handoff=& $field 'handoffMinutes'; $timeBox=& $field 'forcedTimeBox'; $enabledBox=& $field 'forcedEnabledBox'
        Assert ($timeBox.Text -eq '06:15' -and $enabledBox.Checked) "Forced schedule not loaded: $($timeBox.Text)"
        $handoff.Value=77; $timeBox.Text='07:45'
        Sync-Dashboard; Sync-Dashboard
        Assert ($handoff.Value -eq 77 -and $timeBox.Text -eq '07:45') 'A refresh overwrote unsaved settings.'
        $enabledBox.Checked=$false; $told.Clear()
        $type.GetMethod('SaveForcedSchedule',$instance).Invoke($form,@())
        Wait-Until {$told.Count -gt 0} 'Saving the schedule never reported.'
        $saved=Read-Json $config
        Assert ($saved.ForcedSyncTime -eq '07:45' -and $saved.ForcedSyncEnabled -eq $false -and -not $enabledBox.Checked -and $handoff.Value -eq 10) "Schedule not saved or inputs not reloaded: $($told -join ' | ')"
        $handoff.Value=55
        $tabs.SelectedIndex=0; Sync-Dashboard; $tabs.SelectedTab=$settingsTab; Sync-Dashboard
        Assert ($handoff.Value -eq 10) 'Re-entering the settings tab did not reload the saved values.'
        # An unreadable config.json fills no inputs with defaults and allows no save; every
        # refresh reads it again.
        Write-Json $config ([ordered]@{NotifyItEmailEnabled=$true;ForcedSyncTime='06:15';HandoffMinutes=33})
        $tabs.SelectedIndex=0; Sync-Dashboard
        [IO.File]::WriteAllText($config,'{"HandoffMin')
        $tabs.SelectedTab=$settingsTab; Sync-Dashboard
        $writers=& $field 'configWriters'
        Assert ($writers.Count -eq 7 -and @($writers | Where-Object {$_.Enabled}).Count -eq 0) 'Save buttons enabled while config.json cannot be read.'
        Write-Json $config ([ordered]@{NotifyItEmailEnabled=$true;ForcedSyncTime='06:15';HandoffMinutes=33}); Sync-Dashboard
        Assert ($handoff.Value -eq 33 -and @($writers | Where-Object {-not $_.Enabled}).Count -eq 0) "Settings not loaded once config.json could be read again: $($handoff.Value)"
        Write-Json $config ([ordered]@{NotifyItEmailEnabled=$true;ForcedSyncTime='06:15'})

        # The log tab reads only the end of a large log.
        $log=Join-Path $appRoot 'cloud-backup.log'
        [IO.File]::WriteAllText($log,"FIRST error line`n"+('x'*300KB)+"`nLAST error line`n")
        $tabs.SelectedTab=(& $field 'logTab'); Sync-Dashboard
        $logLines=(& $field 'logText').Lines
        Assert ($logLines -contains 'LAST error line' -and $logLines -notcontains 'FIRST error line') "Log tab read the whole file: $($logLines.Count) lines"
        $tabs.SelectedIndex=0; Sync-Dashboard
    } finally { $form.Dispose() }

    'PANEL (Running):'; $dumpRunning; ''
    'PANEL (Completed):'; $dumpCompleted; ''
    'PANEL (absent forced-sync.json):'; $dumpAbsent; ''
    'PASS: ForceSyncNow/UpdateNow (request files, idempotent, no pause, paused/not-running/running messages), direction guard, forced-sync refusal, settings lock and schedule preferences, interactive stop-file ownership, forced-run freshness, tray exit refusal and owned-pause resume, forced panel (absent, running, lost, completed, half-written, incomplete, failed, unknown values, not-applied paths), next run, update state, buttons, headline for every published library status, unreadable or old status.json, monitor state.json (Critical, Warning, silent, half-written), late/missed/skipped forced run in the headline, StaleAwaiting, ForceSyncNow refused while Running, config.json replaced in place, pause button, settings inputs and saves held while config.json is unreadable, log tail (Desktop).'
} finally {
    $env:LOCALAPPDATA=$realLocalAppData
    foreach($process in $served){ try { $process.Kill() } catch {} }
    Remove-Item -Path $testKey -Recurse -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 300
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}
