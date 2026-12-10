param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# 1.8.0 monitor behaviour: update policy, forced-sync reports, liveness, OneDrive preflight and
# audit findings M1-M8. Everything runs under a temp folder on an injected clock. GitHub, the
# webhook, the installer, the updater and the real OneDrive client are stubbed and never touched.
$testRoot = Join-Path $env:TEMP ('OdsmMonitorForced-' + [guid]::NewGuid().ToString('N'))
$data = Join-Path $testRoot 'data'
$libraries = Join-Path $data 'libraries'
$install = Join-Path $testRoot 'install'
New-Item -ItemType Directory -Path $libraries, $install -Force | Out-Null
Set-Content -LiteralPath (Join-Path $install 'MultiLibrarySync.ps1') -Value 'throw "stub: never run"' -Encoding ASCII
$utf8NoBom = New-Object Text.UTF8Encoding($false)
$dashName = 'Projects ' + [char]0x2013 + ' Design'

. (Join-Path $SourceRoot 'OneDriveSyncMonitor.ps1') -LoadFunctionsOnly `
    -ConfigPath (Join-Path $data 'config.json') -LogPath (Join-Path $data 'monitor.log') `
    -StatePath (Join-Path $data 'state.json') -CloudStatePath (Join-Path $data 'cloud-backup-state.json')
$statusPath = Join-Path $data 'update-status.json'
$requestPath = Join-Path $data 'update.request'
$forcedPath = Join-Path $libraries 'forced-sync.json'
$reportedPath = Join-Path $libraries 'forced-sync-reported.json'
$stopPath = Join-Path $libraries 'supervisor.stop'
$session = [Diagnostics.Process]::GetCurrentProcess().SessionId

# Guards for the whole run: no network, no process start, no gh.
function Invoke-RestMethod { param($Uri, $Method, $ContentType, $Body, $TimeoutSec, $Headers)
    if ($Uri -notlike 'https://example.invalid/*') { throw "test tried to contact $Uri" }
    if ($script:webhookFails) { throw 'webhook down' }
    $payload = [Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json
    $payload | Add-Member -NotePropertyName Uri -NotePropertyValue $Uri
    $script:sent += , $payload }
function Invoke-WebRequest { throw 'test tried a web request' }
function Start-Process { throw 'test tried to start a process' }
function Get-GhCliPath { throw 'gh is not installed' }
$script:sent = @(); $script:webhookFails = $false

# Vietnam local time (UTC+7) to UTC.
function Utc([string]$VietnamLocal) {
    [DateTime]::SpecifyKind([DateTime]::ParseExact($VietnamLocal, 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture).AddHours(-7), 'Utc')
}
function Write-Json([string]$Path, $Value) {
    New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force | Out-Null
    [IO.File]::WriteAllText($Path, ($Value | ConvertTo-Json -Depth 6), $utf8NoBom)
}
function Read-Json([string]$Path) { [IO.File]::ReadAllText($Path) | ConvertFrom-Json }
function Read-Log { $path = Join-Path $data 'monitor.log'; if (Test-Path -LiteralPath $path) { [IO.File]::ReadAllText($path) } else { '' } }
function Reset-Data {
    Remove-Item -LiteralPath $data -Recurse -Force -ErrorAction SilentlyContinue
    New-Item -ItemType Directory -Path $libraries -Force | Out-Null
    $script:LastGoodConfig = $null; $script:UpdateStartPending = $true; $script:sent = @(); $script:webhookFails = $false
    $script:ConfigReadError = ''; $script:ConfigUnreadableSinceUtc = $null
}
function New-TestConfig([hashtable]$Change = @{}) {
    $config = [ordered]@{ WebhookUrl = ''; ComputerName = 'TESTPC'; NotifyItEmailEnabled = $true; AutoUpdateEnabled = $true
        SafeRecoveryEnabled = $true; Repository = 'btduy13/onedrive-sync-monitor'; UpdateTime = '04:15'
        ForcedSyncEnabled = $true; ForcedSyncTime = '05:00'; ForcedSyncTimeZone = 'SE Asia Standard Time'; ForcedSyncCatchUpHours = 3 }
    foreach ($key in $Change.Keys) { $config[$key] = $Change[$key] }
    [pscustomobject]$config
}
function Write-Forced([string]$RunId, [string]$Status, $StartedUtc, $HeartbeatUtc, $DeadlineUtc, $Libraries = @(), [string]$Summary = '') {
    Write-Json $forcedPath ([ordered]@{ RunId = $RunId; Trigger = 'Schedule'; Status = $Status; Stage = 'Transfers'
        StartedUtc = $StartedUtc.ToString('o'); HeartbeatUtc = $HeartbeatUtc.ToString('o'); DeadlineUtc = $DeadlineUtc.ToString('o')
        FinishedUtc = ''; Libraries = @($Libraries); Summary = $Summary })
}
# Stubs that let Invoke-OneDriveCheck run: this user's OneDrive is running, no accounts, no Run entries.
function Use-CheckStubs {
    function script:Get-Process { [CmdletBinding()] param($Name, $Id) [pscustomobject]@{ Responding = $true; SessionId = $session; Path = 'C:\fake\OneDrive.exe' } }
    function script:Get-OneDriveAccounts { @() }
    function script:Get-ItemProperty { [CmdletBinding()] param($Path, $Name) }
}
function Invoke-Check([DateTime]$NowUtc) { @(Invoke-OneDriveCheck -NowUtc $NowUtc 6>$null | Where-Object { $_.PSObject.Properties['Issues'] })[-1] }
function Get-Codes($Check) { @($Check.Issues | ForEach-Object { $_.Code }) }
function Write-SupervisorStatus([DateTime]$CheckedUtc, $Items = @()) {
    Write-Json (Join-Path $libraries 'status.json') @{ CheckedUtc = $CheckedUtc.ToString('o'); Libraries = @($Items) }
}

try {
    # 1. The forced-sync and update times are Vietnam local times; an unknown zone falls back to UTC+7.
    & {
        foreach ($zone in @('SE Asia Standard Time', 'No Such Zone')) {
            $slot = Get-DailySlot -NowUtc (Utc '2026-12-11 05:30') -Time '05:00' -TimeZoneId $zone
            Assert ($slot.Utc -eq (Utc '2026-12-11 05:00') -and $slot.Id -eq '20261211-0500') "${zone}: slot $($slot.Utc.ToString('o')) id $($slot.Id)."
            $slot = Get-DailySlot -NowUtc (Utc '2026-12-11 23:30') -Time '04:15' -TimeZoneId $zone
            Assert ($slot.Utc -eq (Utc '2026-12-11 04:15') -and $slot.Id -eq '20261211-0415') "${zone}: late evening slot $($slot.Id)."
        }
    }

    # 2. Update policy: start, daily UpdateTime, deferral by a running forced sync, 6-hour back-off,
    #    Updating states, manual request, certificate backup. update-status.json records each decision.
    & {
        Reset-Data
        $script:MonitorVersion = '1.8.0'
        $script:lookups = 0; $script:installs = @(); $script:latestTag = 'v1.8.0'; $script:installFails = $false
        function Get-LatestReleaseInfo { $script:lookups++; [pscustomobject]@{ tag_name = $script:latestTag; assets = @() } }
        function Start-ReleaseUpdate { param($Release, $Repository, $ReleaseVersion, $PackageVariant, $GhPath)
            if ($script:installFails) { throw 'download failed' }
            $script:installs += [string]$ReleaseVersion; $true }
        $config = New-TestConfig
        function Step([string]$Local, [switch]$NewProcess) {
            if ($NewProcess) { $script:UpdateStartPending = $true }
            Invoke-UpdatePolicy -Config $config -NowUtc (Utc $Local)
        }
        function Get-Status {
            Assert (-not (Test-Path -LiteralPath "$statusPath.tmp")) 'update-status.json temp file left behind.'
            Read-Json $statusPath
        }

        # a. Checked at start, then not again until 04:15 Vietnam time, then once that day.
        Assert ((Step '2026-12-11 03:00') -eq $false) 'start: up to date returned true.'
        $status = Get-Status
        Assert ($script:lookups -eq 1 -and $status.Trigger -eq 'Start' -and $status.Result -eq 'UpToDate' -and $status.CurrentVersion -eq '1.8.0') "start: lookups=$script:lookups status=$($status | ConvertTo-Json -Compress)"
        foreach ($time in @('2026-12-11 03:01', '2026-12-11 04:14')) { Step $time | Out-Null }
        Assert ($script:lookups -eq 1) "checked again before UpdateTime: $script:lookups lookups."
        Step '2026-12-11 04:15' | Out-Null
        Assert ($script:lookups -eq 2 -and (Get-Status).Trigger -eq 'Schedule') "no scheduled check at 04:15: $script:lookups lookups."
        foreach ($time in @('2026-12-11 04:16', '2026-12-11 23:59')) { Step $time | Out-Null }
        Assert ($script:lookups -eq 2) "scheduled check repeated the same day: $script:lookups lookups."

        # b. A forced sync Running with a fresh heartbeat defers the check without using up the slot.
        Write-Forced '20261212-0500' 'Running' (Utc '2026-12-12 04:00') (Utc '2026-12-12 04:14') (Utc '2026-12-12 06:30')
        Step '2026-12-12 04:15' | Out-Null
        $status = Get-Status
        Assert ($script:lookups -eq 2 -and $status.Result -eq 'Deferred' -and $status.Trigger -eq 'Schedule') "deferral: lookups=$script:lookups status=$($status | ConvertTo-Json -Compress)"
        Write-Forced '20261212-0500' 'Running' (Utc '2026-12-12 04:00') (Utc '2026-12-12 04:59') (Utc '2026-12-12 06:30')
        Step '2026-12-12 05:00' | Out-Null
        Assert ($script:lookups -eq 2) 'checked during a running forced sync.'
        Write-Forced '20261212-0500' 'Completed' (Utc '2026-12-12 04:00') (Utc '2026-12-12 05:00') (Utc '2026-12-12 06:30')
        Step '2026-12-12 05:01' | Out-Null
        Assert ($script:lookups -eq 3 -and (Get-Status).Result -eq 'UpToDate') "deferred daily check did not run after the forced sync: $script:lookups lookups."
        Step '2026-12-12 05:02' | Out-Null
        Assert ($script:lookups -eq 3) 'daily check ran twice after the deferral.'
        # A Running record whose heartbeat is 10 minutes old does not block updates.
        Write-Forced '20261213-0500' 'Running' (Utc '2026-12-13 04:00') (Utc '2026-12-13 04:05') (Utc '2026-12-13 06:30')
        Step '2026-12-13 04:15' | Out-Null
        Assert ($script:lookups -eq 4) 'a stale forced-sync heartbeat deferred the update.'
        Remove-Item -LiteralPath $forcedPath

        # c. M1: a failed install is not retried at every monitor start for 6 hours, even after a Deferred record.
        $script:latestTag = 'v1.9.0'; $script:installFails = $true
        Step '2026-12-13 10:00' -NewProcess | Out-Null
        $status = Get-Status
        Assert ($status.Result -eq 'Failed' -and $status.TargetVersion -eq '1.9.0' -and $status.AttemptUtc -eq (Utc '2026-12-13 10:00').ToString('o') -and $status.Detail -match 'download failed') "failed install: $($status | ConvertTo-Json -Compress)"
        $script:installFails = $false
        Step '2026-12-13 10:05' -NewProcess | Out-Null
        Assert ($script:installs.Count -eq 0 -and (Get-Status).Result -eq 'Failed' -and (Get-Status).Detail -match 'retried automatically after') "restart retried the failed target: installs=$($script:installs -join ',')"
        Write-Forced '20261213-1100' 'Running' (Utc '2026-12-13 11:00') (Utc '2026-12-13 11:00') (Utc '2026-12-13 13:30')
        Step '2026-12-13 11:00' -NewProcess | Out-Null
        Assert ((Get-Status).Result -eq 'Deferred') 'restart during a forced sync was not deferred.'
        Remove-Item -LiteralPath $forcedPath
        Step '2026-12-13 11:01' | Out-Null
        Assert ($script:installs.Count -eq 0) 'a Deferred record erased the back-off.'
        Assert ((Step '2026-12-13 16:01' -NewProcess) -eq $true -and ($script:installs -join ',') -eq '1.9.0') "not retried after 6 hours: installs=$($script:installs -join ',')"
        $status = Get-Status
        Assert ($status.Result -eq 'Updating' -and $status.TargetVersion -eq '1.9.0' -and $status.AttemptUtc -eq (Utc '2026-12-13 16:01').ToString('o')) "handover not recorded: $($status | ConvertTo-Json -Compress)"

        # d. A new monitor finding Updating under 10 minutes old does not check; Updating that never
        #    landed is settled as Failed after 15 minutes; one that landed as UpToDate.
        $before = $script:lookups
        Step '2026-12-13 16:04' -NewProcess | Out-Null
        Assert ($script:lookups -eq $before -and -not $script:UpdateStartPending -and (Get-Status).Result -eq 'Updating') 'checked while the updater was verifying.'
        Step '2026-12-13 16:17' | Out-Null
        $status = Get-Status
        Assert ($status.Result -eq 'Failed' -and $status.Detail -match 'did not finish' -and $script:lookups -eq $before) "stale Updating not settled: $($status | ConvertTo-Json -Compress)"
        $script:MonitorVersion = '1.9.0'
        Write-Json $statusPath @{ CheckedUtc = ''; AttemptUtc = (Utc '2026-12-13 16:00').ToString('o'); Trigger = 'Start'; CurrentVersion = '1.8.0'; TargetVersion = '1.9.0'; Result = 'Updating'; Detail = '' }
        Step '2026-12-13 16:20' | Out-Null
        Assert ((Get-Status).Result -eq 'UpToDate') 'landed update left as Updating.'
        $script:MonitorVersion = '1.8.0'

        # e. update.request: honoured at any hour, ignores the back-off, deleted when picked up,
        #    and kept (Deferred) while a forced sync runs.
        Write-Json $statusPath @{ CheckedUtc = ''; AttemptUtc = (Utc '2026-12-13 16:01').ToString('o'); Trigger = 'Start'; CurrentVersion = '1.8.0'; TargetVersion = '1.9.0'; Result = 'Failed'; Detail = '' }
        $script:installs = @()
        Write-Json $requestPath @{ RequestedUtc = (Utc '2026-12-13 16:59').ToString('o') }
        Write-Forced '20261213-1700' 'Running' (Utc '2026-12-13 16:30') (Utc '2026-12-13 16:58') (Utc '2026-12-13 19:00')
        Step '2026-12-13 17:00' | Out-Null
        Assert ((Test-Path -LiteralPath $requestPath) -and (Get-Status).Result -eq 'Deferred' -and (Get-Status).Trigger -eq 'Manual' -and $script:installs.Count -eq 0) 'manual request not deferred during a forced sync.'
        Remove-Item -LiteralPath $forcedPath
        Assert ((Step '2026-12-13 17:01') -eq $true -and ($script:installs -join ',') -eq '1.9.0') 'manual request did not ignore the back-off.'
        Assert (-not (Test-Path -LiteralPath $requestPath) -and (Get-Status).Trigger -eq 'Manual') 'manual request not picked up and deleted.'
        #    The installer deferred a manual update after taking the request file: it is still owed, once.
        Write-Json $statusPath @{ CheckedUtc = (Utc '2026-12-13 17:01').ToString('o'); AttemptUtc = (Utc '2026-12-13 17:01').ToString('o'); Trigger = 'Manual'; CurrentVersion = '1.8.0'; TargetVersion = '1.9.0'; Result = 'Deferred'; Detail = 'A forced sync started during the download.' }
        $script:installs = @()
        Assert ((Step '2026-12-13 17:20') -eq $true -and ($script:installs -join ',') -eq '1.9.0' -and (Get-Status).Trigger -eq 'Manual') 'a manual update the installer deferred was not installed later.'
        Step '2026-12-13 17:21' | Out-Null
        Assert ($script:installs.Count -eq 1) 'a deferred manual update was installed twice.'

        # f. Certificate backup turns automatic updates off (one WARN); a manual request records Failed.
        Write-Json (Join-Path $data 'cloud-backup.json') @{ AuthMode = 'Certificate' }
        Write-Json $statusPath @{ CheckedUtc = ''; AttemptUtc = ''; Trigger = ''; CurrentVersion = '1.8.0'; TargetVersion = ''; Result = 'UpToDate'; Detail = '' }
        Remove-Item -LiteralPath (Join-Path $data 'monitor.log') -ErrorAction SilentlyContinue
        $before = $script:lookups
        Step '2026-12-14 03:00' -NewProcess | Out-Null
        Step '2026-12-14 04:15' | Out-Null
        Assert ($script:lookups -eq $before) 'checked for updates with certificate backup configured.'
        Assert ([regex]::Matches((Read-Log), 'WARN automatic code updates are disabled').Count -eq 1) "certificate WARN not logged once: $(Read-Log)"
        Write-Json $requestPath @{ RequestedUtc = (Utc '2026-12-14 09:00').ToString('o') }
        Step '2026-12-14 09:00' | Out-Null
        $status = Get-Status
        Assert ($script:lookups -eq $before -and $status.Result -eq 'Failed' -and $status.Trigger -eq 'Manual' -and $status.Detail -match 'certificate' -and -not (Test-Path -LiteralPath $requestPath)) "manual with certificate backup: $($status | ConvertTo-Json -Compress)"
        Remove-Item -LiteralPath (Join-Path $data 'cloud-backup.json')

        # g. B5: the installer's deferral records no AttemptUtc (nothing was installed), so it is not a
        #    failed attempt: the update goes ahead when the forced sync ends before 06:30.
        $script:latestTag = 'v1.9.0'; $script:installs = @()
        function Write-InstallerDeferral([string]$Local) {
            Write-Json $statusPath @{ CheckedUtc = (Utc $Local).ToString('o'); AttemptUtc = ''; Trigger = 'Schedule'; CurrentVersion = '1.8.0'; TargetVersion = '1.9.0'; Result = 'Deferred'; Detail = 'A forced sync is running; the update waits until it ends.' }
        }
        Write-InstallerDeferral '2026-12-20 05:01'
        Write-Forced '20261220-0500' 'Running' (Utc '2026-12-20 05:00') (Utc '2026-12-20 05:01') (Utc '2026-12-20 07:30')
        Step '2026-12-20 05:02' -NewProcess | Out-Null
        Assert ($script:installs.Count -eq 0 -and (Get-Status).Result -eq 'Deferred') 'installed during a forced sync.'
        Write-Forced '20261220-0500' 'Completed' (Utc '2026-12-20 05:00') (Utc '2026-12-20 06:20') (Utc '2026-12-20 07:30')
        Assert ((Step '2026-12-20 06:21') -eq $true -and ($script:installs -join ',') -eq '1.9.0') "installer deferral treated as a failed attempt: $((Get-Status) | ConvertTo-Json -Compress)"
        #    A deferral by the monitor itself keeps the back-off of an attempt that failed.
        $script:installs = @()
        Write-Json $statusPath @{ CheckedUtc = (Utc '2026-12-20 23:00').ToString('o'); AttemptUtc = (Utc '2026-12-20 23:00').ToString('o'); Trigger = 'Manual'; CurrentVersion = '1.8.0'; TargetVersion = '1.9.0'; Result = 'Failed'; Detail = 'install failed' }
        Write-Forced '20261221-0300' 'Running' (Utc '2026-12-21 03:00') (Utc '2026-12-21 03:59') (Utc '2026-12-21 05:30')
        Step '2026-12-21 04:00' -NewProcess | Out-Null
        Assert ((Get-Status).Result -eq 'Deferred') 'restart during a forced sync was not deferred.'
        Remove-Item -LiteralPath $forcedPath
        Step '2026-12-21 04:30' | Out-Null
        Assert ($script:installs.Count -eq 0) "a deferral by the monitor erased the back-off: $((Get-Status) | ConvertTo-Json -Compress)"

        # h. B6: after a deferral an automatic check is retried only until 06:30, so an update never lands
        #    as engineers start work after the forced sync; it waits for the next UpdateTime instead.
        $script:installs = @()
        Write-InstallerDeferral '2026-12-21 05:01'
        Write-Forced '20261221-0500' 'Running' (Utc '2026-12-21 05:00') (Utc '2026-12-21 05:01') (Utc '2026-12-21 07:30')
        Step '2026-12-21 05:02' -NewProcess | Out-Null
        Write-Forced '20261221-0500' 'Running' (Utc '2026-12-21 05:00') (Utc '2026-12-21 06:59') (Utc '2026-12-21 07:30')
        Step '2026-12-21 07:00' | Out-Null
        Write-Forced '20261221-0500' 'Completed' (Utc '2026-12-21 05:00') (Utc '2026-12-21 07:05') (Utc '2026-12-21 07:30')
        foreach ($time in @('2026-12-21 07:06', '2026-12-21 12:00', '2026-12-22 04:14')) { Step $time | Out-Null }
        Assert ($script:installs.Count -eq 0) "updated after 06:30 following a deferral: installs=$($script:installs -join ',') status=$((Get-Status) | ConvertTo-Json -Compress)"

        # i. B8: a forced-sync.json that exists but cannot be read counts as a running forced sync.
        [IO.File]::WriteAllText($forcedPath, '{"Status":"Runn', $utf8NoBom)
        $before = $script:lookups
        Step '2026-12-22 04:15' | Out-Null
        Assert ($script:lookups -eq $before -and (Get-Status).Result -eq 'Deferred' -and (Get-Status).Detail -match 'cannot be read') "unreadable forced-sync.json did not defer: $((Get-Status) | ConvertTo-Json -Compress)"
        Remove-Item -LiteralPath $forcedPath
        Assert ((Step '2026-12-22 04:16') -eq $true -and ($script:installs -join ',') -eq '1.9.0') "not updated at the next UpdateTime: installs=$($script:installs -join ',')"
    }

    # 3. Forced-sync reports (M8): one direct webhook send per finished run with per-library numbers,
    #    retried until delivered, stale Running reported as Failed, an operator pause reported once a day.
    & {
        Reset-Data
        $config = New-TestConfig @{ WebhookUrl = 'https://example.invalid/hook' }
        $libs = @(
            [ordered]@{ Id = 'lib1'; Name = $dashName; Status = 'Completed'; CloudChanges = 12; LocalSwept = 4000; Pulled = 2; Pushed = 1; Verified = 3; WaitingForOneDrive = 0; CloudNotApplied = 1; NotAppliedPaths = @('P300\from-cloud.dwg'); Stuck = 0; Review = 1; Pending = 0; Error = '' },
            [ordered]@{ Id = 'lib2'; Name = 'Archive'; Status = 'Blocked'; CloudChanges = 0; LocalSwept = 0; Pulled = 0; Pushed = 0; Verified = 0; WaitingForOneDrive = 0; Stuck = 0; Review = 0; Pending = 5; StaleAwaiting = 3; Error = 'Access denied' })
        Write-Forced '20261211-0500' 'Completed' (Utc '2026-12-11 05:00') (Utc '2026-12-11 05:40') (Utc '2026-12-11 07:30') $libs 'All libraries are current.'
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-11 05:41')
        Assert ($script:sent.Count -eq 1) "completed run: $($script:sent.Count) sends."
        $payload = $script:sent[0]
        Assert ($payload.subject -match '^Forced sync Completed: TESTPC' -and $payload.status -eq 'Completed' -and $payload.Uri -eq 'https://example.invalid/hook') "subject: $($payload.subject)"
        $line = "$dashName (Completed): CloudChanges 12, LocalSwept 4000, Pulled 2, Pushed 1, Verified 3, WaitingForOneDrive 0, CloudNotApplied 1, Stuck 0, Review 1, Pending 0, Failed 0, not applied: P300\from-cloud.dwg"
        # Contract 7: awaiting entries older than 24 hours are counted as StaleAwaiting, shown when there are any.
        Assert ($payload.text.Contains($line) -and $payload.text.Contains('Archive (Blocked):') -and $payload.text.Contains('Pending 5, Failed 0, StaleAwaiting 3, Error Access denied') -and $payload.text.Contains('Summary: All libraries are current.')) "body: $($payload.text)"
        $cardText = @($payload.attachments[0].content.body | ForEach-Object { $_.text; @($_.items) | ForEach-Object { $_.text } }) -join "`n"
        Assert ($cardText.Contains('Forced sync Completed') -and $cardText.Contains($line)) "card: $cardText"
        Assert ((Read-Json $reportedPath).RunId -eq '20261211-0500') 'reported RunId not recorded.'
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-11 05:42')
        Assert ($script:sent.Count -eq 1) 'run reported twice.'

        # Webhook down: nothing recorded, retried next cycle; never through state.json PendingAlerts.
        Write-Forced '20261212-0500' 'Incomplete' (Utc '2026-12-12 05:00') (Utc '2026-12-12 07:30') (Utc '2026-12-12 07:30') $libs 'Deadline reached.'
        $script:webhookFails = $true
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-12 07:31')
        Assert ((Read-Json $reportedPath).RunId -eq '20261211-0500') 'failed send recorded as reported.'
        $script:webhookFails = $false
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-12 07:32')
        Assert ($script:sent.Count -eq 2 -and $script:sent[1].subject -match '^Forced sync Incomplete' -and (Read-Json $reportedPath).RunId -eq '20261212-0500') 'failed send not retried.'
        Assert (-not (Test-Path -LiteralPath (Join-Path $data 'state.json'))) 'report went through the alert state.'

        # Running with a heartbeat over 15 minutes old, or a deadline passed over 15 minutes ago: Failed, once.
        Write-Forced '20261213-0500' 'Running' (Utc '2026-12-13 05:00') (Utc '2026-12-13 05:20') (Utc '2026-12-13 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-13 05:30')
        Assert ($script:sent.Count -eq 2) 'running run with a 10 minute old heartbeat reported.'
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-13 05:36')
        Assert ($script:sent.Count -eq 3 -and $script:sent[2].subject -match '^Forced sync Failed' -and $script:sent[2].text -match 'supervisor stopped during the run') "stale heartbeat: $($script:sent[-1].text)"
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-13 05:50')
        Assert ($script:sent.Count -eq 3) 'stale run reported twice.'
        Write-Forced '20261214-0500' 'Running' (Utc '2026-12-14 05:00') (Utc '2026-12-14 07:44') (Utc '2026-12-14 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-14 07:44')
        Assert ($script:sent.Count -eq 3) 'run 14 minutes past its deadline reported.'
        Write-Forced '20261214-0500' 'Running' (Utc '2026-12-14 05:00') (Utc '2026-12-14 07:45') (Utc '2026-12-14 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-14 07:46')
        Assert ($script:sent.Count -eq 4 -and $script:sent[3].subject -match '^Forced sync Failed') 'run past its deadline not reported as Failed.'

        # Operator pause at the forced-sync time: one Failed "sync is paused" report that day; the
        # last run is not reported again. An interactive pause is not reported.
        Set-Content -LiteralPath $stopPath -Value ('operator ' + (Utc '2026-12-14 20:00').ToString('o')) -Encoding ASCII
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-15 04:59')
        Assert ($script:sent.Count -eq 4) 'paused report before the forced-sync time.'
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-15 05:01')
        Assert ($script:sent.Count -eq 5 -and $script:sent[4].subject -match '^Forced sync Failed: TESTPC \(run 20261215-0500\)' -and $script:sent[4].text -match 'sync is paused') "paused: $($script:sent[-1].subject) / $($script:sent[-1].text)"
        $reported = Read-Json $reportedPath
        Assert ($reported.RunId -eq '20261214-0500' -and $reported.PausedRunId -eq '20261215-0500') "paused record: $($reported | ConvertTo-Json -Compress)"
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-15 09:00')
        Assert ($script:sent.Count -eq 5) 'paused day reported twice, or the last run again.'
        # B3: the supervisor waits for an interactive pause to lift, so it is reported only if it is
        # still in place when the catch-up window (ForcedSyncCatchUpHours) closes, once.
        Set-Content -LiteralPath $stopPath -Value ('interactive 4242 ' + (Utc '2026-12-16 04:50').ToString('o')) -Encoding ASCII
        foreach ($time in @('2026-12-16 05:01', '2026-12-16 07:59')) { Invoke-ForcedSyncReport -Config $config -NowUtc (Utc $time) }
        Assert ($script:sent.Count -eq 5) 'interactive pause reported before the catch-up window closed.'
        foreach ($time in @('2026-12-16 08:00', '2026-12-16 08:30')) { Invoke-ForcedSyncReport -Config $config -NowUtc (Utc $time) }
        Assert ($script:sent.Count -eq 6 -and $script:sent[5].subject -match '\(run 20261216-0500\)' -and $script:sent[5].text -match 'sync is paused') "interactive pause at the end of the catch-up window: $($script:sent.Count) sends, $($script:sent[-1].text)"
        Remove-Item -LiteralPath $stopPath

        # No webhook: the report is logged and marked reported.
        Write-Forced '20261216-0500' 'Completed' (Utc '2026-12-16 05:00') (Utc '2026-12-16 05:30') (Utc '2026-12-16 07:30') $libs 'Done.'
        Invoke-ForcedSyncReport -Config (New-TestConfig) -NowUtc (Utc '2026-12-16 05:31')
        Assert ($script:sent.Count -eq 6 -and (Read-Log) -match 'forced sync report \(no webhook configured\): Forced sync Completed' -and (Read-Json $reportedPath).RunId -eq '20261216-0500') 'report without webhook not logged and marked.'

        # B1: a run reported Failed because its heartbeat went stale that later reaches a final status
        # (the supervisor came back and resumed it) gets exactly one follow-up with its real result.
        $before = $script:sent.Count
        Write-Forced '20261217-0500' 'Running' (Utc '2026-12-17 05:00') (Utc '2026-12-17 05:20') (Utc '2026-12-17 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-17 05:36')
        Assert ($script:sent.Count -eq $before + 1 -and $script:sent[-1].subject -match '^Forced sync Failed') 'stale run not reported as Failed.'
        Write-Forced '20261217-0500' 'Running' (Utc '2026-12-17 05:00') (Utc '2026-12-17 05:50') (Utc '2026-12-17 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-17 05:51')
        Write-Forced '20261217-0500' 'Running' (Utc '2026-12-17 05:00') (Utc '2026-12-17 06:00') (Utc '2026-12-17 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-17 06:20')
        Assert ($script:sent.Count -eq $before + 1) 'resumed run reported again while running.'
        Write-Forced '20261217-0500' 'Completed' (Utc '2026-12-17 05:00') (Utc '2026-12-17 06:40') (Utc '2026-12-17 07:30') $libs 'All libraries are current.'
        foreach ($time in @('2026-12-17 06:41', '2026-12-17 06:42')) { Invoke-ForcedSyncReport -Config $config -NowUtc (Utc $time) }
        Assert ($script:sent.Count -eq $before + 2 -and $script:sent[-1].subject -match '^Forced sync Completed: TESTPC \(run 20261217-0500\)' -and $script:sent[-1].text.Contains('Summary: All libraries are current.')) "final result after a stale report: $($script:sent.Count - $before) sends, $($script:sent[-1].subject)"
        $reported = Read-Json $reportedPath
        Assert ($reported.RunId -eq '20261217-0500' -and $reported.ReportedStatus -eq 'Completed') "reported record: $($reported | ConvertTo-Json -Compress)"

        # Contract 3: a run stopped by an interactive pause ends Incomplete and its continuation
        # '<RunId>-2' is a run of its own; each is reported once.
        $before = $script:sent.Count
        Write-Forced '20261218-0500' 'Incomplete' (Utc '2026-12-18 05:00') (Utc '2026-12-18 05:20') (Utc '2026-12-18 07:30') $libs 'Paused for a dashboard action.'
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-18 05:21')
        Write-Forced '20261218-0500-2' 'Running' (Utc '2026-12-18 05:25') (Utc '2026-12-18 05:30') (Utc '2026-12-18 07:30')
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-18 05:31')
        Write-Forced '20261218-0500-2' 'Completed' (Utc '2026-12-18 05:25') (Utc '2026-12-18 06:10') (Utc '2026-12-18 07:30') $libs 'All libraries are current.'
        foreach ($time in @('2026-12-18 06:11', '2026-12-18 06:12')) { Invoke-ForcedSyncReport -Config $config -NowUtc (Utc $time) }
        Assert ($script:sent.Count -eq $before + 2 -and $script:sent[-2].subject -match 'Incomplete: TESTPC \(run 20261218-0500\)' -and $script:sent[-1].subject -match 'Completed: TESTPC \(run 20261218-0500-2\)') "paused run and its continuation: $(@($script:sent | Select-Object -Skip $before | ForEach-Object { $_.subject }) -join ' | ')"

        # B2: an operator pause report covers the 'missed' record the supervisor writes for that day
        # when the pause lifts after the catch-up window; a run that did start after it is reported.
        $before = $script:sent.Count
        Set-Content -LiteralPath $stopPath -Value ('operator ' + (Utc '2026-12-18 20:00').ToString('o')) -Encoding ASCII
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-19 05:01')
        Remove-Item -LiteralPath $stopPath
        Write-Forced '20261219-0500' 'Completed' (Utc '2026-12-19 06:00') (Utc '2026-12-19 06:50') (Utc '2026-12-19 08:30') $libs 'All libraries are current.'
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-19 06:51')
        Assert ($script:sent.Count -eq $before + 2 -and $script:sent[-1].subject -match 'Completed: TESTPC \(run 20261219-0500\)') 'catch-up run after a paused report not reported.'
        Set-Content -LiteralPath $stopPath -Value ('operator ' + (Utc '2026-12-19 20:00').ToString('o')) -Encoding ASCII
        Invoke-ForcedSyncReport -Config $config -NowUtc (Utc '2026-12-20 05:01')
        Remove-Item -LiteralPath $stopPath
        Write-Json $forcedPath ([ordered]@{ RunId = '20261220-0500'; Trigger = 'Schedule'; Status = 'Failed'; Stage = 'Done'; StartedUtc = ''; DeadlineUtc = ''
            FinishedUtc = (Utc '2026-12-20 09:00').ToString('o'); Libraries = @(); Summary = 'The forced sync due at 2026-12-20 05:00 was missed.' })
        foreach ($time in @('2026-12-20 09:01', '2026-12-20 09:02')) { Invoke-ForcedSyncReport -Config $config -NowUtc (Utc $time) }
        Assert ($script:sent.Count -eq $before + 3) "missed record reported after the paused-day report: $(@($script:sent | Select-Object -Skip $before | ForEach-Object { $_.subject }) -join ' | ')"

        # B4: config.json missing with no last good settings: no webhook is known, so the report is not
        # marked sent; it goes out once config.json can be read.
        Write-Forced '20261221-0500' 'Completed' (Utc '2026-12-21 05:00') (Utc '2026-12-21 05:30') (Utc '2026-12-21 07:30') $libs 'Done.'
        $script:LastGoodConfig = $null
        Invoke-ForcedSyncReport -Config (Get-MonitorConfig) -NowUtc (Utc '2026-12-21 05:31')
        Assert ((Read-Json $reportedPath).RunId -ne '20261221-0500') 'report marked sent while config.json could not be read.'
        Write-Json (Join-Path $data 'config.json') @{ WebhookUrl = 'https://example.invalid/hook'; ComputerName = 'TESTPC' }
        $before = $script:sent.Count
        Invoke-ForcedSyncReport -Config (Get-MonitorConfig) -NowUtc (Utc '2026-12-21 05:32')
        Assert ($script:sent.Count -eq $before + 1 -and (Read-Json $reportedPath).RunId -eq '20261221-0500') 'report not sent once config.json could be read.'
    }

    # 4. Liveness: the supervisor is alive while status.json or the forced-sync heartbeat is under 15
    #    minutes old. M4: checked from the libraries folder even with no Run entry.
    & {
        Reset-Data
        Use-CheckStubs
        $now = Utc '2026-12-11 06:30'
        Write-SupervisorStatus $now.AddMinutes(-90)
        Write-Forced '20261211-0500' 'Running' (Utc '2026-12-11 05:00') $now.AddMinutes(-2) (Utc '2026-12-11 07:30')
        Assert ((Get-Codes (Invoke-Check $now)) -notcontains 'Library.SupervisorUnavailable') 'fresh forced-sync heartbeat not treated as alive.'
        Write-Forced '20261211-0500' 'Running' (Utc '2026-12-11 05:00') $now.AddMinutes(-20) (Utc '2026-12-11 07:30')
        Assert ((Get-Codes (Invoke-Check $now)) -contains 'Library.SupervisorUnavailable') 'dead supervisor without a Run entry not reported.'
        # B9: a separate thread writes the heartbeat, so a hung run keeps it fresh. From 15 minutes past
        # the run's deadline the heartbeat no longer counts.
        foreach ($case in @(@{ At = '2026-12-11 07:44'; Dead = $false }, @{ At = '2026-12-11 07:46'; Dead = $true })) {
            Write-Forced '20261211-0500' 'Running' (Utc '2026-12-11 05:00') (Utc $case.At).AddMinutes(-1) (Utc '2026-12-11 07:30')
            Assert (((Get-Codes (Invoke-Check (Utc $case.At))) -contains 'Library.SupervisorUnavailable') -eq $case.Dead) "hung supervisor with a live heartbeat at $($case.At): expected unavailable=$($case.Dead)."
        }
        Write-SupervisorStatus $now.AddMinutes(-1)
        Assert ((Get-Codes (Invoke-Check $now)) -notcontains 'Library.SupervisorUnavailable') 'fresh status.json not treated as alive.'
        # A standard install (no libraries folder) has no supervisor to check.
        Remove-Item -LiteralPath $libraries -Recurse -Force
        Assert (@((Get-Codes (Invoke-Check $now)) | Where-Object { $_ -like 'Library.*' }).Count -eq 0 -and -not (Test-Path -LiteralPath $libraries)) 'standard install checked or created the libraries folder.'
    }

    # 5. M4 pause: an operator pause warns after 60 minutes and hides the stale-status check; an
    #    unreadable or empty stop file is an operator pause dated by the file.
    & {
        Reset-Data
        Use-CheckStubs
        $now = Utc '2026-12-11 10:00'
        Write-SupervisorStatus $now.AddHours(-3)
        Set-Content -LiteralPath $stopPath -Value ('operator ' + $now.AddMinutes(-59).ToString('o')) -Encoding ASCII
        $codes = Get-Codes (Invoke-Check $now)
        Assert ($codes -notcontains 'Library.Paused' -and $codes -notcontains 'Library.SupervisorUnavailable') "59 minute pause: $($codes -join ',')"
        Set-Content -LiteralPath $stopPath -Value ('operator ' + $now.AddMinutes(-61).ToString('o')) -Encoding ASCII
        $check = Invoke-Check $now
        Assert (@($check.Issues | Where-Object { $_.Code -eq 'Library.Paused' -and $_.Severity -eq 'Warning' -and $_.Message -match '61 minutes' }).Count -eq 1) "61 minute pause: $(Get-Codes $check)"
        # B3: a pause for one action that never lifted (its owner hung, or the resume failed) is a
        # problem too: any pause older than 60 minutes warns.
        Set-Content -LiteralPath $stopPath -Value ('interactive 4242 ' + $now.AddMinutes(-59).ToString('o')) -Encoding ASCII
        Assert ((Get-Codes (Invoke-Check $now)) -notcontains 'Library.Paused') '59 minute interactive pause warned.'
        Set-Content -LiteralPath $stopPath -Value ('interactive 4242 ' + $now.AddHours(-3).ToString('o')) -Encoding ASCII
        $check = Invoke-Check $now
        Assert (@($check.Issues | Where-Object { $_.Code -eq 'Library.Paused' -and $_.Severity -eq 'Warning' -and $_.Message -match '180 minutes' -and $_.Message -match '4242' }).Count -eq 1) "3 hour interactive pause: $(@($check.Issues | ForEach-Object { $_.Message }) -join ' | ')"
        Set-Content -LiteralPath $stopPath -Value '' -Encoding ASCII
        (Get-Item -LiteralPath $stopPath).LastWriteTimeUtc = $now.AddHours(-2)
        Assert ((Get-Codes (Invoke-Check $now)) -contains 'Library.Paused') 'empty stop file not treated as an operator pause.'
        Remove-Item -LiteralPath $stopPath
        Assert ((Get-Codes (Invoke-Check $now)) -contains 'Library.SupervisorUnavailable') 'stale status after the pause not reported.'
    }

    # 6. M4 resume: a pause whose helper process has gone is resumed with -Enable; a live owner,
    #    an operator pause or an empty stop file is never resumed.
    & {
        Reset-Data
        $script:enables = @()
        function Start-Process { [CmdletBinding()] param($FilePath, $ArgumentList, $WindowStyle) $script:enables += [string]$ArgumentList }
        # The process table as Windows shows it to this user: Get-Process cannot read the start time of
        # a process of another user (a service that reused the id after a reboot); CIM can.
        function Get-Process { [CmdletBinding()] param($Name, $Id)
            if (-not $script:owner) { return }
            $process = [pscustomobject]@{ Id = 4242; Created = $script:owner.Created }
            if ($script:owner.OtherUser) { $process | Add-Member -MemberType ScriptProperty -Name StartTime -Value { throw 'Access is denied' } }
            else { $process | Add-Member -MemberType ScriptProperty -Name StartTime -Value { $this.Created } }
            $process }
        function Get-CimInstance { [CmdletBinding()] param($ClassName, $Filter)
            if ($script:cimFails) { throw 'WMI is not available' }
            if ($script:owner -and $Filter -match '4242') { [pscustomobject]@{ ProcessId = 4242; CreationDate = $script:owner.Created } } }
        $pausedAt = [DateTime]::UtcNow.AddMinutes(-5)
        Set-Content -LiteralPath $stopPath -Value ('interactive 4242 ' + $pausedAt.ToString('o')) -Encoding ASCII
        $script:owner = $null; $script:cimFails = $false
        Invoke-PausedSyncRecovery -InstallPath $install
        Assert ($script:enables.Count -eq 1 -and $script:enables[0] -match '-Enable' -and $script:enables[0].Contains((Join-Path $install 'MultiLibrarySync.ps1')) -and $script:enables[0].Contains($libraries)) "dead owner: $($script:enables -join ' | ')"
        foreach ($otherUser in @($false, $true)) {
            $script:owner = @{ Created = $pausedAt.AddHours(-1).ToLocalTime(); OtherUser = $otherUser }
            Invoke-PausedSyncRecovery -InstallPath $install
        }
        Assert ($script:enables.Count -eq 1) 'resumed while the owner is still running.'
        $script:owner = @{ Created = $pausedAt.AddMinutes(1).ToLocalTime(); OtherUser = $false }
        Invoke-PausedSyncRecovery -InstallPath $install
        Assert ($script:enables.Count -eq 2) 'a reused process id kept sync paused.'
        # B3: the id reused by a process this user cannot inspect.
        $script:owner = @{ Created = $pausedAt.AddMinutes(1).ToLocalTime(); OtherUser = $true }
        Invoke-PausedSyncRecovery -InstallPath $install
        Assert ($script:enables.Count -eq 3) 'an id reused by another user''s process kept sync paused forever.'
        # Unknown owner (WMI down): the pause stays, and the 60 minute warning reports it.
        $script:cimFails = $true
        Invoke-PausedSyncRecovery -InstallPath $install
        Assert ($script:enables.Count -eq 3) 'resumed without knowing whether the owner still runs.'
        $script:cimFails = $false
        $script:owner = $null
        foreach ($content in @(('operator ' + $pausedAt.ToString('o')), '', 'disabled')) {
            Set-Content -LiteralPath $stopPath -Value $content -Encoding ASCII
            Invoke-PausedSyncRecovery -InstallPath $install
        }
        Assert ($script:enables.Count -eq 3) 'an operator pause was resumed.'
    }

    # 7. M3: Retrying for an hour, or Pending for an hour with no new transfer, raises a Warning.
    & {
        Reset-Data
        Use-CheckStubs
        $t0 = Utc '2026-12-11 09:00'
        function Step([int]$Minutes, [string]$RetryStatus, [string]$Transfer) {
            $now = $t0.AddMinutes($Minutes)
            Write-SupervisorStatus $now @(
                @{ Id = 'a'; Name = 'Alpha'; Status = $RetryStatus; LastTransferUtc = '' },
                @{ Id = 'b'; Name = 'Beta'; Status = 'Pending'; LastTransferUtc = $Transfer })
            $check = Invoke-Check $now
            [pscustomobject]@{ Retrying = @($check.Issues | Where-Object { $_.Code -eq 'Library.Retrying' -and $_.Account -eq 'Alpha' }).Count
                Pending = @($check.Issues | Where-Object { $_.Code -eq 'Library.Pending' -and $_.Account -eq 'Beta' }).Count }
        }
        $r = Step 0 'Retrying' 'x1'; Assert ($r.Retrying + $r.Pending -eq 0) 'warned at once.'
        $r = Step 30 'Retrying' 'x2'; Assert ($r.Retrying + $r.Pending -eq 0) 'warned after 30 minutes.'
        $r = Step 61 'Retrying' 'x2'; Assert ($r.Retrying -eq 1 -and $r.Pending -eq 0) "61 min: retrying=$($r.Retrying) pending=$($r.Pending) (a transfer at 30 min resets Pending)."
        $r = Step 91 'Retrying' 'x2'; Assert ($r.Pending -eq 1) 'Pending with no transfer for an hour not reported.'
        $r = Step 92 'Monitoring' 'x2'; $r = Step 93 'Retrying' 'x2'; Assert ($r.Retrying -eq 0) 'Retrying clock not reset by a healthy cycle.'
    }

    # 8. M2: three supervisor restarts in an hour raise a Critical issue with the last error entry,
    #    and the restart cooldown grows to 30 minutes.
    & {
        Reset-Data
        Use-CheckStubs
        $now = Utc '2026-12-11 12:00'
        Write-SupervisorStatus $now.AddMinutes(-1)
        function Write-Recovery([int[]]$Ago) {
            Write-Json (Join-Path $libraries 'supervisor-recovery.json') @{ LastAttemptUtc = $now.AddMinutes(-$Ago[-1]).ToString('o'); Action = 'StartMissingSupervisor'
                Restarts = @($Ago | ForEach-Object { $now.AddMinutes(-$_).ToString('o') }) }
        }
        [IO.File]::WriteAllText((Join-Path $libraries 'supervisor-error.log'), "2026-12-11 04:00:00Z (non-fatal) first problem`r`n   at a`r`n`r`n2026-12-11 04:50:00Z Graph token expired`r`n   at b`r`n`r`n", $utf8NoBom)
        Write-Recovery @(50, 30, 10)
        $check = Invoke-Check $now
        $loop = @($check.Issues | Where-Object { $_.Code -eq 'Library.SupervisorCrashLoop' })
        Assert ($loop.Count -eq 1 -and $loop[0].Severity -eq 'Critical' -and $loop[0].Message -match 'restarted 3 times' -and $loop[0].Message -match 'Graph token expired' -and $loop[0].Message -notmatch 'first problem' -and $check.Status -eq 'Critical') "crash loop: $($loop | ConvertTo-Json -Compress)"
        Write-Recovery @(70, 30, 10)
        Assert ((Get-Codes (Invoke-Check $now)) -notcontains 'Library.SupervisorCrashLoop') 'two restarts in the last hour reported as a crash loop.'

        $script:supervisorStarts = 0
        $exe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $expected = '"' + $exe + '" -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + (Join-Path $install 'MultiLibrarySync.ps1') + '" -DataRoot "' + $libraries + '"'
        function Get-ItemProperty { [CmdletBinding()] param($Path, $Name) [pscustomobject]@{ OneDriveMultiLibrarySync = $expected } }
        function Start-Process { [CmdletBinding()] param($FilePath, $ArgumentList, $WindowStyle) $script:supervisorStarts++ }
        $mutexName = 'Local\OdsmTestSupervisor-' + [guid]::NewGuid().ToString('N')
        $config = New-TestConfig
        Write-Recovery @(70, 20, 10)
        Invoke-SafeMultiLibraryRecovery -Config $config -InstallPath $install -MutexName $mutexName -NowUtc $now
        Assert ($script:supervisorStarts -eq 1) 'normal 5 minute cooldown did not restart.'
        Write-Recovery @(50, 30, 10)
        Invoke-SafeMultiLibraryRecovery -Config $config -InstallPath $install -MutexName $mutexName -NowUtc $now
        Assert ($script:supervisorStarts -eq 1) 'crash loop restarted after 10 minutes.'
        Write-Recovery @(55, 45, 31)
        Invoke-SafeMultiLibraryRecovery -Config $config -InstallPath $install -MutexName $mutexName -NowUtc $now
        $recorded = Read-Json (Join-Path $libraries 'supervisor-recovery.json')
        Assert ($script:supervisorStarts -eq 2 -and @($recorded.Restarts).Count -eq 4) "crash loop restart after 31 minutes: starts=$script:supervisorStarts restarts=$(@($recorded.Restarts).Count)"
    }

    # 9. OneDrive preflight: from 10 minutes before the forced-sync time until that day's run has
    #    finished (or while any run is Running), a stopped OneDrive is started even with safe recovery
    #    off; a running OneDrive is never restarted for it.
    & {
        Reset-Data
        $config = New-TestConfig
        $cases = @(
            @{ At = '2026-12-11 04:49'; Record = $null; Expected = $false },
            @{ At = '2026-12-11 04:50'; Record = $null; Expected = $true },
            @{ At = '2026-12-11 07:59'; Record = @('20261210-0500', 'Completed', '2026-12-10 05:00'); Expected = $true },
            @{ At = '2026-12-11 05:45'; Record = @('20261211-0500', 'Completed', '2026-12-11 05:00'); Expected = $false },
            @{ At = '2026-12-11 14:10'; Record = @('20261211-1400', 'Running', '2026-12-11 14:00'); Expected = $true },
            # B7: no run started that day (paused, missed, dead supervisor): the window closes when the
            # catch-up window does, and is closed while sync is paused; a Running record past its deadline
            # is a run that died.
            @{ At = '2026-12-11 08:00'; Record = @('20261210-0500', 'Completed', '2026-12-10 05:00'); Expected = $false },
            @{ At = '2026-12-11 13:00'; Record = @('20261210-0500', 'Completed', '2026-12-10 05:00'); Expected = $false },
            @{ At = '2026-12-11 05:00'; Record = $null; Stop = 'operator'; Expected = $false },
            @{ At = '2026-12-11 05:00'; Record = $null; Stop = 'interactive 4242'; Expected = $false },
            @{ At = '2026-12-11 16:31'; Record = @('20261211-1400', 'Running', '2026-12-11 14:00'); Expected = $false })
        foreach ($case in $cases) {
            Remove-Item -LiteralPath $forcedPath, $stopPath -ErrorAction SilentlyContinue
            if ($case.Record) { Write-Forced $case.Record[0] $case.Record[1] (Utc $case.Record[2]) (Utc $case.Record[2]) (Utc $case.Record[2]).AddHours(2) }
            if ($case.Stop) { Set-Content -LiteralPath $stopPath -Value ($case.Stop + ' ' + (Utc '2026-12-11 04:30').ToString('o')) -Encoding ASCII }
            Assert ((Test-ForcedSyncWindow -Config $config -NowUtc (Utc $case.At)) -eq $case.Expected) "window at $($case.At) with $($case.Record -join '/') $($case.Stop): expected $($case.Expected)."
        }
        Remove-Item -LiteralPath $forcedPath, $stopPath -ErrorAction SilentlyContinue
        Assert (-not (Test-ForcedSyncWindow -Config (New-TestConfig @{ ForcedSyncEnabled = $false }) -NowUtc (Utc '2026-12-11 05:00'))) 'window open with forced sync disabled.'

        $script:oneDriveStarts = 0
        function Get-TrustedOneDriveExecutable { 'C:\fake\OneDrive.exe' }
        function Start-SessionOneDrive { param($Path, $Attempts) $script:oneDriveStarts++; $true }
        $stopped = [pscustomobject]@{ Issues = @([pscustomobject]@{ Code = 'Process.Stopped' }) }
        $running = [pscustomobject]@{ Issues = @() }
        $off = New-TestConfig @{ SafeRecoveryEnabled = $false }
        Invoke-SafeOneDriveRecovery -Result $stopped -Config $off
        Assert ($script:oneDriveStarts -eq 0) 'started OneDrive with safe recovery off outside the window.'
        Invoke-SafeOneDriveRecovery -Result $stopped -Config $off -ForcedSyncWindow $true
        Assert ($script:oneDriveStarts -eq 1) 'OneDrive not started before the forced sync.'
        Invoke-SafeOneDriveRecovery -Result $running -Config $off -ForcedSyncWindow $true
        Assert ($script:oneDriveStarts -eq 1) 'running OneDrive started again.'
        Write-Json (Join-Path $data 'recovery-state.json') @{ LastAttemptUtc = [DateTime]::UtcNow.AddMinutes(-10).ToString('o'); Action = 'StartOnly'; Verified = $true }
        Invoke-SafeOneDriveRecovery -Result $stopped -Config (New-TestConfig)
        Assert ($script:oneDriveStarts -eq 1) 'normal 30 minute cooldown ignored.'
        Invoke-SafeOneDriveRecovery -Result $stopped -Config (New-TestConfig) -ForcedSyncWindow $true
        Assert ($script:oneDriveStarts -eq 2) 'OneDrive that quit 10 minutes after a start not restarted in the window.'
    }

    # 10. M6/B4: a missing or unreadable config keeps the last good settings (webhook, AutoUpdateEnabled)
    #     and, once that has lasted 5 minutes (not a save in progress), raises Critical
    #     Alert.ConfigUnreadable in the alert, state.json and the log.
    & {
        Reset-Data
        Use-CheckStubs
        $configPath = Join-Path $data 'config.json'
        $goodText = '{"WebhookUrl":"https://example.invalid/kept","AutoUpdateEnabled":false,"UpdateTime":"03:30"}'
        [IO.File]::WriteAllText($configPath, $goodText, $utf8NoBom)
        $good = Get-MonitorConfig
        Assert ($good.WebhookUrl -eq 'https://example.invalid/kept' -and $good.UpdateTime -eq '03:30') 'good config not read.'
        [IO.File]::WriteAllText($configPath, '{"WebhookUrl":', $utf8NoBom)
        $check = Invoke-Check (Utc '2026-12-11 09:00')
        Assert ((Get-Codes $check) -notcontains 'Alert.ConfigUnreadable') "config unreadable for a moment raised an alert: $(Get-Codes $check)"
        $check = Invoke-Check (Utc '2026-12-11 09:05')
        Assert (@($check.Issues | Where-Object { $_.Code -eq 'Alert.ConfigUnreadable' -and $_.Severity -eq 'Critical' }).Count -eq 1) "torn config: $(Get-Codes $check)"
        Assert ($script:sent.Count -ge 1 -and $script:sent[-1].Uri -eq 'https://example.invalid/kept' -and @($script:sent[-1].issues.code) -contains 'Alert.ConfigUnreadable') 'alert not sent to the last good webhook.'
        $kept = Get-MonitorConfig
        Assert ($kept.WebhookUrl -eq 'https://example.invalid/kept' -and $kept.AutoUpdateEnabled -eq $false -and $kept.UpdateTime -eq '03:30') "torn config fell back to defaults: $($kept | ConvertTo-Json -Compress)"
        $state = Read-Json (Join-Path $data 'state.json')
        Assert ($state.Status -eq 'Critical' -and @($state.Issues.Code) -contains 'Alert.ConfigUnreadable') 'state.json does not show the unreadable config.'
        Assert ((Read-Log) -match 'ERROR config could not be read') 'unreadable config not logged as ERROR.'
        $script:LastGoodConfig = $null
        Assert ((Get-MonitorConfig).AutoUpdateEnabled -eq $false) 'unreadable config at monitor start turned auto-update on.'
        [IO.File]::WriteAllText($configPath, '{"WebhookUrl":"https://example.invalid/kept"}', $utf8NoBom)
        Assert ((Get-Codes (Invoke-Check (Utc '2026-12-11 09:06'))) -notcontains 'Alert.ConfigUnreadable') 'repaired config still reported.'

        # B4: config.json missing (a writer between delete and move) is the same: the last good settings
        # stay, and the defaults never become the last good settings.
        [IO.File]::WriteAllText($configPath, $goodText, $utf8NoBom)
        Get-MonitorConfig | Out-Null
        Remove-Item -LiteralPath $configPath
        $missing = Get-MonitorConfig
        Assert ($missing.WebhookUrl -eq 'https://example.invalid/kept' -and $missing.AutoUpdateEnabled -eq $false -and $missing.UpdateTime -eq '03:30') "missing config fell back to defaults: $($missing | ConvertTo-Json -Compress)"
        [IO.File]::WriteAllText($configPath, '{"WebhookUrl":', $utf8NoBom)
        Assert ((Get-MonitorConfig).WebhookUrl -eq 'https://example.invalid/kept') 'a missing config replaced the last good settings with defaults.'
        Remove-Item -LiteralPath $configPath
        $script:LastGoodConfig = $null
        Assert ((Get-MonitorConfig).AutoUpdateEnabled -eq $false) 'missing config at monitor start turned auto-update on.'
    }

    # 11. M7: monitor.log rotates to monitor.log.1 at 5 MB.
    & {
        Reset-Data
        $log = Join-Path $data 'monitor.log'
        # Each line is about 45 bytes: the first stays below 5 MB, the second crosses it, the third rotates.
        [IO.File]::WriteAllBytes($log, (New-Object byte[] (5MB - 50)))
        Write-MonitorLog 'still below the limit'
        Assert (-not (Test-Path -LiteralPath "$log.1")) 'rotated below 5 MB.'
        Write-MonitorLog 'crossed the limit'
        Write-MonitorLog 'after rotation'
        Assert ((Get-Item -LiteralPath "$log.1").Length -ge 5MB -and (Get-Item -LiteralPath $log).Length -lt 1KB -and (Read-Log) -match 'after rotation') 'log not rotated at 5 MB.'
    }

    # 12. M5: a second monitor for the same user logs one line and leaves before its loop starts.
    & {
        Reset-Data
        $mutexName = 'Local\OdsmTestMonitor-' + [guid]::NewGuid().ToString('N')
        $childLog = Join-Path $data 'child.log'
        $child = Join-Path $testRoot 'second-monitor.ps1'
        Set-Content -LiteralPath $child -Encoding ASCII -Value @'
param($Source, $Data, $MutexName, $Log)
. (Join-Path $Source 'OneDriveSyncMonitor.ps1') -LoadFunctionsOnly -ConfigPath (Join-Path $Data 'config.json') -LogPath $Log `
    -StatePath (Join-Path $Data 'state.json') -CloudStatePath (Join-Path $Data 'cloud-backup-state.json')
# Entering the loop must not touch anything real: the first cycle stops the process.
function Invoke-OneDriveCheck { throw 'loop entered' }
function Start-Sleep { throw 'loop entered' }
Invoke-MonitorLoop -MutexName $MutexName
'@
        function Invoke-Child {
            $arguments = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -Source "{1}" -Data "{2}" -MutexName "{3}" -Log "{4}"' -f $child, $SourceRoot, $data, $mutexName, $childLog
            (Microsoft.PowerShell.Management\Start-Process -FilePath (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe') `
                -ArgumentList $arguments -WindowStyle Hidden -Wait -PassThru).ExitCode
        }
        $held = New-Object Threading.Mutex($true, $mutexName)
        try { $exitCode = Invoke-Child }
        finally { $held.ReleaseMutex(); $held.Dispose() }
        $text = [IO.File]::ReadAllText($childLog)
        $lines = @($text -split "`r?`n" | Where-Object { $_ })
        Assert ($exitCode -eq 0 -and $lines.Count -eq 1 -and $text -match 'another monitor is already running' -and $text -notmatch 'monitor started') "second monitor: exit=$exitCode log=$text"
        Remove-Item -LiteralPath $childLog
        Invoke-Child | Out-Null
        Assert ([IO.File]::ReadAllText($childLog) -match 'monitor started') 'the only monitor did not start its loop.'
    }
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}
'PASS: 12 monitor 1.8.0 scenarios (update policy, forced-sync reports, liveness, pause, preflight, M1-M8; nothing real touched).'
