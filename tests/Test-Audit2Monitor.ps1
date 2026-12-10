param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# Audit round 2, monitor health and alerting (MON-1..MON-8, MON-10). Everything runs under a temp folder
# with LOCALAPPDATA redirected there. The webhook, OneDrive, the supervisor and the registry are stubbed;
# nothing on the network, no real process and no real setting is touched.
$testRoot = Join-Path $env:TEMP ('OdsmAudit2Monitor-' + [guid]::NewGuid().ToString('N'))
$data = Join-Path $testRoot 'data'
$libraries = Join-Path $data 'libraries'
$install = Join-Path $testRoot 'install'
$syncRoot = Join-Path $testRoot 'root'
New-Item -ItemType Directory -Path $libraries, $install, $syncRoot -Force | Out-Null
Set-Content -LiteralPath (Join-Path $install 'MultiLibrarySync.ps1') -Value 'throw "stub: never run"' -Encoding ASCII
$utf8NoBom = New-Object Text.UTF8Encoding($false)
$savedEnvironment = @{}
foreach ($name in 'LOCALAPPDATA', 'OneDriveCommercial', 'OneDriveConsumer', 'OneDrive') { $savedEnvironment[$name] = [Environment]::GetEnvironmentVariable($name, 'Process') }
$env:LOCALAPPDATA = Join-Path $testRoot 'la'
$accountName = 'BusinessFixture'
$diagDir = Join-Path $env:LOCALAPPDATA ('Microsoft\OneDrive\logs\' + $accountName)
New-Item -ItemType Directory -Path $diagDir -Force | Out-Null

. (Join-Path $SourceRoot 'OneDriveSyncMonitor.ps1') -LoadFunctionsOnly `
    -ConfigPath (Join-Path $data 'config.json') -LogPath (Join-Path $data 'monitor.log') `
    -StatePath (Join-Path $data 'state.json') -CloudStatePath (Join-Path $data 'cloud-backup-state.json')
$statePath = Join-Path $data 'state.json'
$configPath = Join-Path $data 'config.json'
$forcedPath = Join-Path $libraries 'forced-sync.json'
$reportedPath = Join-Path $libraries 'forced-sync-reported.json'
$recoveryPath = Join-Path $libraries 'supervisor-recovery.json'
$stallSignal = Join-Path $libraries 'onedrive-stall.json'

# Guards for the whole run: the webhook is a stub, no process is started or stopped.
$script:sent = @(); $script:hookMode = 'ok'
function Invoke-RestMethod { param($Uri, $Method, $ContentType, $Body, $TimeoutSec, $Headers)
    if ($Uri -notlike 'https://example.invalid/*') { throw "test tried to contact $Uri" }
    $script:sent += , ([Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json)
    if ($script:hookMode -eq 'timeout') { throw (New-Object Net.WebException('The operation has timed out', [Net.WebExceptionStatus]::Timeout)) }
    if ($script:hookMode -eq 'fail') { throw 'webhook answered 500' } }
function Invoke-WebRequest { throw 'test tried a web request' }
function Start-Process { throw 'test tried to start a process' }
function Stop-Process { throw 'test tried to stop a process' }

function Write-Json([string]$Path, $Value) {
    New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force | Out-Null
    [IO.File]::WriteAllText($Path, ($Value | ConvertTo-Json -Depth 8), $utf8NoBom)
}
function Read-Json([string]$Path) { [IO.File]::ReadAllText($Path) | ConvertFrom-Json }
function Read-Log { $path = Join-Path $data 'monitor.log'; if (Test-Path -LiteralPath $path) { [IO.File]::ReadAllText($path) } else { '' } }
function Reset-Data {
    if (Test-Path -LiteralPath $statePath) { (Get-Item -LiteralPath $statePath).IsReadOnly = $false }
    Remove-Item -LiteralPath $data -Recurse -Force -ErrorAction SilentlyContinue
    New-Item -ItemType Directory -Path $libraries -Force | Out-Null
    $script:LastGoodConfig = $null; $script:ConfigReadError = ''; $script:ConfigUnreadableSinceUtc = $null
    $script:WebhookUnreadable = $false; $script:UnsavedState = $null; $script:ForcedReportNotBeforeUtc = $null
    $script:sent = @(); $script:hookMode = 'ok'
    Write-Json $configPath @{ WebhookUrl = 'https://example.invalid/hook'; ComputerName = 'PC01'; AutoUpdateEnabled = $false; ReminderMinutes = 60 }
}
function Set-Diag([hashtable]$Values = @{}) {
    # SyncDiagnostics.log in OneDrive's own "key = value" layout.
    $base = [ordered]@{ BytesDownloaded = 0; BytesToDownload = 0; BytesToUpload = 0; BytesUploaded = 0; numFileDownloads = 10
        numFileFailedDownloads = 0; numFileFailedUploads = 0; numFileInWarning = 0; numFileUploads = 100; numLocalChanges = 0
        numRealizerErrorsReported = 0; numUploadErrorsReported = 0; scanStateStallDetected = 0; successfulBytesDownloadedTotal = 1000
        successfulBytesUploadedTotal = 5000; syncStallDetected = 0; timeUtc = [DateTime]::UtcNow.ToString('o') }
    foreach ($key in @($Values.Keys)) { $base[$key] = $Values[$key] }
    $lines = @('Sync Diagnostics - Sync Progress', '', 'SyncProgressState: 0', '') + @($base.Keys | ForEach-Object { '{0} = {1}' -f $_, $base[$_] })
    [IO.File]::WriteAllLines((Join-Path $diagDir 'SyncDiagnostics.log'), [string[]]$lines)
}
function Write-SupervisorStatus([DateTime]$CheckedUtc) { Write-Json (Join-Path $libraries 'status.json') @{ CheckedUtc = $CheckedUtc.ToString('o'); Libraries = @() } }
# Stubs that let Invoke-OneDriveCheck run against the fixture account and diagnostics.
function Use-CheckStubs {
    function script:Get-SessionOneDriveProcess { @([pscustomobject]@{ Id = 1; Path = 'C:\fake\OneDrive.exe'; Responding = $true }) }
    function script:Get-OneDriveAccounts { @([pscustomobject]@{ Name = $accountName; Root = $syncRoot; Properties = [pscustomobject]@{ GetOnlineStatus = 2; LastSignInResult = '0' } }) }
    function script:Get-ItemProperty { [CmdletBinding()] param([Parameter(Position = 0)]$Path, [Parameter(Position = 1)]$Name) }
}
function Invoke-Check { @(Invoke-OneDriveCheck -NowUtc ([DateTime]::UtcNow) 6>$null | Where-Object { $_.PSObject.Properties['Issues'] })[-1] }
function Get-Codes($Check) { @($Check.Issues | ForEach-Object { $_.Code }) }
function Set-NoProgressSince([int]$MinutesAgo) {
    $state = Read-Json $statePath
    $state.Accounts.$accountName.NoProgressSinceUtc = [DateTime]::UtcNow.AddMinutes(-$MinutesAgo).ToString('o')
    Write-Json $statePath $state
}

$failures = @()
function Test-Case([string]$Name, [scriptblock]$Body) {
    try { & $Body; "PASS $Name" }
    catch { "FAIL $Name : $($_.Exception.Message)"; $script:failures += $Name }
}

# The real account lookup, kept before the check stubs replace it.
$realGetOneDriveAccounts = ${function:Get-OneDriveAccounts}
try {
    Use-CheckStubs

    Test-Case 'MON-1 a large upload that moves the live byte counters is progress, not a stall' {
        Reset-Data
        Write-SupervisorStatus ([DateTime]::UtcNow)
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 2GB }; $null = Invoke-Check
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 2GB }; $null = Invoke-Check
        Set-NoProgressSince 16
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 8GB }
        $check = Invoke-Check
        Assert ((Get-Codes $check) -notcontains 'Sync.NoProgress') "upload in flight reported as no progress: $(Get-Codes $check)"
        Assert (-not (Test-Path -LiteralPath $stallSignal)) 'onedrive-stall.json written for an upload in flight.'
        Assert ((Read-Json $statePath).Accounts.$accountName.Progress.BytesUploaded -eq 8GB) 'live upload bytes not kept in state.json.'
        # Downloads count the same way.
        Set-NoProgressSince 16
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 8GB; BytesDownloaded = 1GB }
        Assert ((Get-Codes (Invoke-Check)) -notcontains 'Sync.NoProgress') 'download in flight reported as no progress.'
        # Control: nothing moves for 16 minutes -> Critical, and the supervisor is told.
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 8GB; BytesDownloaded = 1GB }; $null = Invoke-Check
        Set-NoProgressSince 16
        $check = Invoke-Check
        Assert ((Get-Codes $check) -contains 'Sync.NoProgress' -and (Test-Path -LiteralPath $stallSignal)) "a real stall was not reported: $(Get-Codes $check)"
    }

    Test-Case 'MON-1 an upload that keeps restarting and finishes nothing for 12 hours is a stall' {
        Reset-Data
        Write-SupervisorStatus ([DateTime]::UtcNow)
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 2GB }; $null = Invoke-Check
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 0 }
        $check = Invoke-Check
        Assert ((Get-Codes $check) -notcontains 'Sync.NoProgress') "one restart reported as a stall: $(Get-Codes $check)"
        Assert ([string](Read-Json $statePath).Accounts.$accountName.NoCompletedSinceUtc) 'the time since the last finished file is not kept.'
        $state = Read-Json $statePath
        $state.Accounts.$accountName.NoCompletedSinceUtc = [DateTime]::UtcNow.AddHours(-13).ToString('o')
        Write-Json $statePath $state
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 1GB }
        $check = Invoke-Check
        Assert ((Get-Codes $check) -contains 'Sync.NoProgress') "13 hours of moving bytes with no finished file is not reported: $(Get-Codes $check)"
        # A file finishes: the clock starts again.
        Set-Diag @{ numLocalChanges = 1; BytesToUpload = 31GB; BytesUploaded = 0; numFileUploads = 101 }
        $check = Invoke-Check
        Assert ((Get-Codes $check) -notcontains 'Sync.NoProgress') "a finished file did not clear the stall: $(Get-Codes $check)"
        Assert (-not [string](Read-Json $statePath).Accounts.$accountName.NoCompletedSinceUtc) 'the clock was not reset by a finished file.'
    }

    Test-Case 'MON-2 the stall restart waits while a forced sync is running' {
        Reset-Data
        $now = [DateTime]::UtcNow
        Write-Json $forcedPath @{ RunId = '20261211-0500'; Status = 'Running'; Stage = 'Settle'; StartedUtc = $now.AddMinutes(-20).ToString('o')
            HeartbeatUtc = $now.ToString('o'); DeadlineUtc = $now.AddMinutes(100).ToString('o') }
        $stallPath = Join-Path $data 'stall-recovery.json'
        Write-Json $stallPath @{ StallSinceUtc = $now.AddMinutes(-31).ToString('o'); LastRestartUtc = '' }
        $script:actions = @()
        function Get-TrustedOneDriveExecutable { 'C:\fake\OneDrive.exe' }
        function Start-Process { [CmdletBinding()] param($FilePath, $ArgumentList, $WindowStyle, [switch]$PassThru) $script:actions += "Start-Process $ArgumentList"; $null }
        function Wait-SessionOneDrive { param([bool]$Running, [int]$Seconds) $true }
        function Start-SessionOneDrive { param($Path, $Attempts) $script:actions += 'Start-SessionOneDrive'; $true }
        $result = [pscustomobject]@{ Issues = @(New-MonitorIssue -Code 'Sync.NoProgress' -Severity Critical -Message 'x') }
        $config = [pscustomobject]@{ StallRestartEnabled = $true; StallRestartMinutes = 30 }
        Invoke-OneDriveStallRecovery -Result $result -Config $config
        $record = Read-Json $stallPath
        Assert ($script:actions.Count -eq 0) "OneDrive restarted during a forced sync: $($script:actions -join ', ')"
        Assert ($record.LastDecision -eq 'Waiting' -and $record.StallSinceUtc) "decision during a forced sync: $($record | ConvertTo-Json -Compress)"
        # Control: once the forced sync has finished the restart goes ahead.
        Write-Json $forcedPath @{ RunId = '20261211-0500'; Status = 'Completed'; StartedUtc = $now.AddMinutes(-20).ToString('o') }
        Invoke-OneDriveStallRecovery -Result $result -Config $config
        Assert ((Read-Json $stallPath).LastDecision -eq 'Restart' -and $script:actions -contains 'Start-SessionOneDrive') "no restart after the forced sync: $($script:actions -join ', ')"
    }

    Test-Case 'MON-3 an unreadable supervisor-recovery.json does not stop the supervisor restart' {
        $exe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $expected = '"' + $exe + '" -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + (Join-Path $install 'MultiLibrarySync.ps1') + '" -DataRoot "' + $libraries + '"'
        function Get-ItemProperty { [CmdletBinding()] param([Parameter(Position = 0)]$Path, [Parameter(Position = 1)]$Name) [pscustomobject]@{ OneDriveMultiLibrarySync = $expected } }
        function Start-Process { [CmdletBinding()] param($FilePath, $ArgumentList, $WindowStyle) $script:starts++ }
        $mutexName = 'Local\OdsmTestAudit2-' + [guid]::NewGuid().ToString('N')
        $cases = [ordered]@{ zeros = (New-Object byte[] 180); empty = (New-Object byte[] 0); array = [Text.Encoding]::ASCII.GetBytes('[1,2]'); text = [Text.Encoding]::ASCII.GetBytes('"x"') }
        foreach ($case in $cases.Keys) {
            Reset-Data
            [IO.File]::WriteAllBytes($recoveryPath, $cases[$case])
            $script:starts = 0
            Invoke-SafeMultiLibraryRecovery -Config @{ SafeRecoveryEnabled = $true } -InstallPath $install -DataRoot $libraries -MutexName $mutexName -NowUtc ([DateTime]::UtcNow)
            $rewritten = Read-Json $recoveryPath
            Assert ($script:starts -eq 1) "$case recovery file: supervisor starts = $script:starts"
            Assert (@($rewritten.Restarts).Count -eq 1 -and $rewritten.LastAttemptUtc) "$case recovery file not rewritten: $([IO.File]::ReadAllText($recoveryPath))"
        }
        # The writer flushes the temp file to disk before it replaces the old one.
        Assert ((${function:Save-MonitorJson}.ToString()) -match '\.Flush\(\$true\)') 'Save-MonitorJson does not flush to disk before the replace.'
        $probe = Join-Path $data 'probe.json'
        Save-MonitorJson -Path $probe -Value @{ A = 1 }; Save-MonitorJson -Path $probe -Value @{ A = 2 }
        $bytes = [IO.File]::ReadAllBytes($probe)
        Assert ((Read-Json $probe).A -eq 2 -and $bytes[0] -eq [byte][char]'{' -and -not (Test-Path -LiteralPath ($probe + '.tmp'))) 'Save-MonitorJson output changed.'
    }

    Test-Case 'MON-4 an unlinked OneDrive with the inherited variable is not configured' {
        Reset-Data
        $registryRoot = 'HKCU:\Software\Microsoft\OneDrive\Accounts'
        function Test-Path { [CmdletBinding()] param([Parameter(Position = 0)][string[]]$Path, [string[]]$LiteralPath, $PathType)
            if ($LiteralPath -eq $registryRoot) { return $script:accountsKey }
            Microsoft.PowerShell.Management\Test-Path @PSBoundParameters }
        function Get-ChildItem { [CmdletBinding()] param([Parameter(Position = 0)][string[]]$Path, [string[]]$LiteralPath)
            if ($LiteralPath -eq $registryRoot) { return @() }
            Microsoft.PowerShell.Management\Get-ChildItem @PSBoundParameters }
        foreach ($name in 'OneDriveCommercial', 'OneDriveConsumer', 'OneDrive') { [Environment]::SetEnvironmentVariable($name, $null, 'Process') }
        [Environment]::SetEnvironmentVariable('OneDriveCommercial', $syncRoot, 'Process')
        [Environment]::SetEnvironmentVariable('OneDrive', $syncRoot, 'Process')
        $script:accountsKey = $true
        $accounts = @(& $realGetOneDriveAccounts)
        Assert ($accounts.Count -eq 0) "unlinked account still found: $(@($accounts.Name) -join ',')"
        # The fallback stays for a machine whose account key is not there yet.
        $script:accountsKey = $false
        $accounts = @(& $realGetOneDriveAccounts)
        Assert ($accounts.Count -eq 1 -and $accounts[0].Name -eq 'OneDriveCommercial') "fallback without the key: $(@($accounts.Name) -join ',')"
    }

    Test-Case 'MON-5 an undecryptable webhook is its own state, logged once, retried each cycle' {
        Reset-Data
        Write-SupervisorStatus ([DateTime]::UtcNow)
        Set-Diag
        $blob = -join (1..120 | ForEach-Object { '{0:X2}' -f ($_ * 7 % 256) })
        Write-Json $configPath @{ WebhookUrlProtected = $blob; ComputerName = 'PC01'; AutoUpdateEnabled = $true; StallMinutes = 20 }
        $config = Get-MonitorConfig; $config = Get-MonitorConfig; $config = Get-MonitorConfig
        Assert (-not $script:ConfigReadError -and $config.WebhookUrl -eq '' -and $config.AutoUpdateEnabled -eq $true -and $config.StallMinutes -eq 20) "config with an undecryptable webhook treated as torn: error='$script:ConfigReadError' autoUpdate=$($config.AutoUpdateEnabled)"
        $logged = [regex]::Matches((Read-Log), 'webhook cannot be decrypted').Count
        Assert ($logged -eq 1) "undecryptable webhook logged $logged times."
        $check = Invoke-Check
        Assert ((Get-Codes $check) -notcontains 'Alert.ConfigUnreadable') "raised as a torn config: $(Get-Codes $check)"
        Assert ((Read-Json $statePath).WebhookUnreadable -eq $true) 'state.json does not show WebhookUnreadable.'
        Write-Json $forcedPath @{ RunId = '20261211-0500'; Status = 'Completed'; Summary = 'All verified.'; StartedUtc = [DateTime]::UtcNow.AddHours(-1).ToString('o') }
        Invoke-ForcedSyncReport -Config $config
        Assert (-not (Test-Path -LiteralPath $reportedPath) -and (Read-Log) -match 'waits until the webhook can be read') 'forced sync report marked done without a webhook.'
        # Entered again: read on the next cycle, the waiting report goes out.
        $protected = ConvertTo-SecureString 'https://example.invalid/hook' -AsPlainText -Force | ConvertFrom-SecureString
        Write-Json $configPath @{ WebhookUrlProtected = $protected; ComputerName = 'PC01'; AutoUpdateEnabled = $true }
        $config = Get-MonitorConfig
        Assert ($config.WebhookUrl -eq 'https://example.invalid/hook' -and -not $script:WebhookUnreadable) 'webhook not read again.'
        $null = Invoke-Check
        Assert ((Read-Json $statePath).WebhookUnreadable -eq $false) 'state.json still shows WebhookUnreadable.'
        Invoke-ForcedSyncReport -Config $config
        Assert ((Test-Path -LiteralPath $reportedPath) -and @($script:sent | Where-Object { $_.reason -eq 'forced-sync' }).Count -eq 1) 'waiting report not sent once the webhook is readable.'
    }

    Test-Case 'MON-6 a numeric GetOnlineStatus is not an issue; a failed sign-in still is' {
        Reset-Data
        Set-Diag
        foreach ($value in @(2, '2', 0, 'Completed', 'SomethingNew')) {
            $account = [pscustomobject]@{ Name = $accountName; Root = $syncRoot; Properties = [pscustomobject]@{ GetOnlineStatus = $value; LastSignInResult = '0' } }
            $issues = @()
            Add-AccountIssues -Snapshot (Get-AccountSnapshot -Account $account) -PreviousSnapshot $null -StaleMinutes 30 -StallMinutes 15 -Issues ([ref]$issues)
            Assert ($issues.Count -eq 0) "GetOnlineStatus '$value' raised: $(@($issues.Code) -join ',')"
        }
        $account = [pscustomobject]@{ Name = $accountName; Root = $syncRoot; Properties = [pscustomobject]@{ GetOnlineStatus = 2; LastSignInResult = '2147942402' } }
        $issues = @()
        Add-AccountIssues -Snapshot (Get-AccountSnapshot -Account $account) -PreviousSnapshot $null -StaleMinutes 30 -StallMinutes 15 -Issues ([ref]$issues)
        Assert (@($issues | Where-Object { $_.Code -eq 'Account.SignIn' -and $_.Severity -eq 'Critical' }).Count -eq 1) 'failed sign-in not reported.'
    }

    Test-Case 'MON-7 failure counters alert on growth only, and clear when it stops' {
        Reset-Data
        Write-SupervisorStatus ([DateTime]::UtcNow)
        Set-Diag @{ numFileFailedUploads = 41; numFileFailedDownloads = 95 }; $c1 = Invoke-Check
        Set-Diag @{ numFileFailedUploads = 41; numFileFailedDownloads = 95 }; $c2 = Invoke-Check
        Set-Diag @{ numFileFailedUploads = 45; numFileFailedDownloads = 95 }; $c3 = Invoke-Check
        Set-Diag @{ numFileFailedUploads = 45; numFileFailedDownloads = 95 }; $c4 = Invoke-Check
        Assert ($c1.Status -eq 'Healthy' -and $c2.Status -eq 'Healthy') "old totals reported: $(Get-Codes $c1) / $(Get-Codes $c2)"
        $grown = @($c3.Issues | Where-Object { $_.Code -eq 'Sync.FailedUploads' })
        Assert ($c3.Status -eq 'Warning' -and $grown.Count -eq 1 -and $grown[0].Message -match '\b4 new\b' -and (Get-Codes $c3) -notcontains 'Sync.FailedDownloads') "growth: $(Get-Codes $c3) $($grown.Message)"
        Assert ($c4.Status -eq 'Healthy') "issue did not clear when growth stopped: $(Get-Codes $c4)"
        # A torn read (counters read as zero) is not growth on the next whole read.
        $torn = [pscustomobject]@{ DiagnosticsReadable = $false; ErrorCounters = [pscustomobject]@{ FailedUploads = 0 } }
        $issues = @()
        Add-AccountIssues -Snapshot $c4.Accounts[0] -PreviousSnapshot $torn -StaleMinutes 30 -StallMinutes 15 -Issues ([ref]$issues)
        Assert ($issues.Count -eq 0) "torn read counted as growth: $(@($issues.Code) -join ',')"
    }

    Test-Case 'MON-8 a crash loop stays raised and backed off until the supervisor has been up 30 minutes' {
        Reset-Data
        $exe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $expected = '"' + $exe + '" -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + (Join-Path $install 'MultiLibrarySync.ps1') + '" -DataRoot "' + $libraries + '"'
        function Get-ItemProperty { [CmdletBinding()] param([Parameter(Position = 0)]$Path, [Parameter(Position = 1)]$Name) [pscustomobject]@{ OneDriveMultiLibrarySync = $expected } }
        $script:starts = @()
        function Start-Process { [CmdletBinding()] param($FilePath, $ArgumentList, $WindowStyle) $script:starts += $script:minute }
        $mutexName = 'Local\OdsmTestAudit2-' + [guid]::NewGuid().ToString('N')
        $t0 = [DateTime]::UtcNow.Date.AddHours(1)
        # The supervisor dies a minute after every start: no status is ever published. Main-loop order.
        $toggles = @(); $previous = $false
        for ($script:minute = 0; $script:minute -le 240; $script:minute++) {
            $now = $t0.AddMinutes($script:minute)
            $raised = [bool](Get-SupervisorCrashLoopIssue -LibrariesRoot $libraries -NowUtc $now)
            if ($raised -ne $previous) { $toggles += ('{0}:{1}' -f $script:minute, $raised); $previous = $raised }
            Invoke-SafeMultiLibraryRecovery -Config @{ SafeRecoveryEnabled = $true } -InstallPath $install -DataRoot $libraries -MutexName $mutexName -NowUtc $now
        }
        $gaps = @(for ($i = 3; $i -lt $script:starts.Count; $i++) { $script:starts[$i] - $script:starts[$i - 1] })
        Assert (($script:starts[0..2] -join ',') -eq '0,5,10' -and @($gaps | Where-Object { $_ -lt 30 }).Count -eq 0) "back-off not kept: restarts at $($script:starts -join ',')"
        Assert ($toggles.Count -eq 1 -and $toggles[0] -eq '11:True') "crash-loop issue flapped: $($toggles -join ' ')"
        # It stays up: its status is written more than 30 minutes after its last restart.
        $last = $t0.AddMinutes($script:starts[-1])
        Write-SupervisorStatus $last.AddMinutes(31)
        Assert (-not (Get-SupervisorCrashLoopIssue -LibrariesRoot $libraries -NowUtc $last.AddMinutes(32))) 'crash loop still raised after 30 minutes up.'
        # When it later stops, it is restarted after the normal 5 minutes and the count starts again.
        $script:minute = -1
        Invoke-SafeMultiLibraryRecovery -Config @{ SafeRecoveryEnabled = $true } -InstallPath $install -DataRoot $libraries -MutexName $mutexName -NowUtc $last.AddMinutes(40)
        $record = Read-Json $recoveryPath
        Assert ($script:starts[-1] -eq -1 -and @($record.Restarts).Count -eq 1 -and $record.CrashLoop -eq $false) "after a stable run: $($record | ConvertTo-Json -Compress)"
    }

    Test-Case 'MON-10 an unwritable state.json does not resend the alert every cycle' {
        Reset-Data
        Write-SupervisorStatus ([DateTime]::UtcNow)
        Set-Diag; $null = Invoke-Check
        Assert ($script:sent.Count -eq 0) 'healthy start sent an alert.'
        Set-Diag @{ syncStallDetected = 1 }
        (Get-Item -LiteralPath $statePath).IsReadOnly = $true
        try { foreach ($i in 1..5) { $check = Invoke-Check } }
        finally { (Get-Item -LiteralPath $statePath).IsReadOnly = $false }
        Assert ($check.Status -eq 'Critical' -and $script:sent.Count -eq 1) "alerts sent with state.json unwritable: $($script:sent.Count)"
        Assert ((Read-Log) -match 'state file could not be saved') 'unwritable state.json not logged.'
        $null = Invoke-Check
        Assert ($null -eq $script:UnsavedState -and (Read-Json $statePath).Status -eq 'Critical' -and $script:sent.Count -eq 1) 'state.json not written again once possible.'
    }

    Test-Case 'MON-10 a forced sync report that timed out is not sent again before 5 minutes' {
        Reset-Data
        $config = Get-MonitorConfig
        $t = [DateTime]::UtcNow
        Write-Json $forcedPath @{ RunId = '20261211-0500'; Status = 'Completed'; Summary = 'All verified.'; StartedUtc = $t.AddHours(-1).ToString('o') }
        $script:hookMode = 'timeout'
        foreach ($minute in 0, 1, 2, 4) { Invoke-ForcedSyncReport -Config $config -NowUtc $t.AddMinutes($minute) }
        Assert ($script:sent.Count -eq 1 -and -not (Test-Path -LiteralPath $reportedPath)) "timed-out report sent $($script:sent.Count) times within 5 minutes."
        $script:hookMode = 'ok'
        Invoke-ForcedSyncReport -Config $config -NowUtc $t.AddMinutes(5)
        Assert ($script:sent.Count -eq 2 -and (Test-Path -LiteralPath $reportedPath)) 'report not sent again after 5 minutes.'
        # Any other failure is still retried on the next cycle.
        Reset-Data
        $config = Get-MonitorConfig
        Write-Json $forcedPath @{ RunId = '20261211-0500'; Status = 'Completed'; Summary = 'All verified.'; StartedUtc = $t.AddHours(-1).ToString('o') }
        $script:hookMode = 'fail'
        Invoke-ForcedSyncReport -Config $config -NowUtc $t
        $script:hookMode = 'ok'
        Invoke-ForcedSyncReport -Config $config -NowUtc $t.AddMinutes(1)
        Assert ($script:sent.Count -eq 2 -and (Test-Path -LiteralPath $reportedPath)) 'a failed report was not retried next cycle.'
    }
}
finally {
    if (Test-Path -LiteralPath $statePath) { (Get-Item -LiteralPath $statePath).IsReadOnly = $false }
    foreach ($name in $savedEnvironment.Keys) { [Environment]::SetEnvironmentVariable($name, $savedEnvironment[$name], 'Process') }
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
}

if ($failures.Count) { "FAIL: $($failures.Count) audit-2 monitor scenario(s) failed: $($failures -join '; ')"; exit 1 }
'PASS: audit-2 monitor health and alerting scenarios (no live data changed).'
exit 0
