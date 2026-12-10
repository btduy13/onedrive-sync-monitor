[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\config.json'),
    [int]$IntervalSeconds = 60,
    [int]$StallMinutes = 15,
    [int]$ReminderMinutes = 60,
    [int]$DiagnosticsStaleMinutes = 30,
    [string]$LogPath = '',
    [string]$StatePath = '',
    [string]$CloudStatePath = '',
    [string]$WebhookUrl = '',
    [switch]$Once,
    [switch]$LoadFunctionsOnly,
    [switch]$TestAlert,
    [switch]$EnableItEmail,
    [switch]$DisableItEmail
)

$ErrorActionPreference = 'Stop'
$script:MonitorName = 'OneDriveSyncMonitor'
$script:MonitorVersion = '1.2.0'
$versionFile = Join-Path $PSScriptRoot 'version.json'
if (Test-Path -LiteralPath $versionFile) {
    try { $script:MonitorVersion = [string](Get-Content -LiteralPath $versionFile -Raw | ConvertFrom-Json).version } catch { }
}
$script:DefaultRepository = 'btduy13/onedrive-sync-monitor'
# The update check at monitor start; cleared once it is decided (a Deferred check stays pending).
$script:UpdateStartPending = $true
# The last config.json that could be read, kept so a torn file never falls back to defaults.
$script:LastGoodConfig = $null
$script:ConfigReadError = ''
# When config.json became unreadable; a save in progress is not worth an alert, a lasting fault is.
$script:ConfigUnreadableSinceUtc = $null
# The saved webhook secret cannot be decrypted (shown in state.json as WebhookUnreadable).
$script:WebhookUnreadable = $false
# state.json could not be written: the last state is kept here so alerts are not sent again each cycle.
$script:UnsavedState = $null
# A webhook send that timed out may have been delivered: the forced sync report is not sent again before this.
$script:ForcedReportNotBeforeUtc = $null

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $LogPath = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\monitor.log'
}
if ([string]::IsNullOrWhiteSpace($StatePath)) {
    $StatePath = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\state.json'
}
if ([string]::IsNullOrWhiteSpace($CloudStatePath)) {
    $CloudStatePath = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup-state.json'
}
if ($IntervalSeconds -lt 15) { $IntervalSeconds = 15 }
if ($StallMinutes -lt 1) { $StallMinutes = 1 }
if ($ReminderMinutes -lt 0) { $ReminderMinutes = 0 }
if ($DiagnosticsStaleMinutes -lt 5) { $DiagnosticsStaleMinutes = 5 }
$script:LibrariesRoot = Join-Path (Split-Path -Parent $CloudStatePath) 'libraries'
$script:UpdateStatusPath = Join-Path (Split-Path -Parent $ConfigPath) 'update-status.json'
$script:UpdateRequestPath = Join-Path (Split-Path -Parent $ConfigPath) 'update.request'

function Ensure-ParentDirectory {
    param([Parameter(Mandatory = $true)][string]$Path)
    $parent = Split-Path -Parent -Path $Path
    if (-not [string]::IsNullOrWhiteSpace($parent) -and -not (Test-Path -LiteralPath $parent)) {
        New-Item -ItemType Directory -Path $parent -Force | Out-Null
    }
}

function Read-MonitorJsonFile {
    # The supervisor and backup engine write UTF-8 without a BOM, which Get-Content
    # in Windows PowerShell 5.1 would decode as ANSI. They also swap files in with
    # File.Replace, so a read can briefly fail while the file is locked.
    param([Parameter(Mandatory = $true)][string]$Path, [int]$Attempts = 3)
    for ($attempt = 1; ; $attempt++) {
        try { return ([IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) | ConvertFrom-Json) }
        catch {
            if ($attempt -ge $Attempts) { throw }
            Start-Sleep -Milliseconds 250
        }
    }
}

function Read-MonitorJsonOrNull {
    # A missing file is normal; an unreadable one is logged and treated as missing.
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    try { return Read-MonitorJsonFile -Path $Path }
    catch { Write-MonitorLog "WARN $Path could not be read: $($_.Exception.Message)"; return $null }
}

function Save-MonitorJson {
    # Temp file, then replace: a reader never sees a half-written file.
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)]$Value)
    Ensure-ParentDirectory -Path $Path
    $temp = $Path + '.tmp'
    $bytes = (New-Object Text.UTF8Encoding($false)).GetBytes(($Value | ConvertTo-Json -Depth 10))
    # Flushed to disk before the replace: an unflushed file can survive a power cut as zeros.
    $stream = New-Object IO.FileStream($temp, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try { $stream.Write($bytes, 0, $bytes.Length); $stream.Flush($true) }
    finally { $stream.Dispose() }
    if (Test-Path -LiteralPath $Path -PathType Leaf) { [IO.File]::Replace($temp, $Path, [NullString]::Value) }
    else { [IO.File]::Move($temp, $Path) }
}

# Supervisor states that are normal work, not a problem. Stalls are caught by the
# CheckedUtc age check, by Library.StuckFile, and after an hour of Retrying or Pending
# without progress by Get-LibraryHealthWatch.
$script:HealthyLibraryStatuses = @('Monitoring', 'Scanning', 'InProgress', 'Pending', 'Retrying', 'WriteVerified')

function Write-MonitorLog {
    param([Parameter(Mandatory = $true)][string]$Message)
    try {
        Ensure-ParentDirectory -Path $LogPath
        $log = Get-Item -LiteralPath $LogPath -ErrorAction SilentlyContinue
        if ($log -and $log.Length -ge 5MB) { Move-Item -LiteralPath $LogPath -Destination ($LogPath + '.1') -Force }
        $line = '{0} {1}' -f ([DateTime]::Now.ToString('yyyy-MM-dd HH:mm:ss')), $Message
        Add-Content -LiteralPath $LogPath -Value $line -Encoding UTF8
    }
    catch {
        Write-Host "[$script:MonitorName] Cannot write log: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

function Get-ProtectedStringPlainText {
    param([string]$ProtectedValue)
    if ([string]::IsNullOrWhiteSpace($ProtectedValue)) { return '' }

    if ($ProtectedValue.Length % 2 -ne 0 -or $ProtectedValue -notmatch '^[0-9a-fA-F]+$') {
        throw 'Protected webhook value is not a Windows DPAPI string.'
    }
    $cipherBytes = New-Object byte[] ($ProtectedValue.Length / 2)
    for ($index = 0; $index -lt $cipherBytes.Length; $index++) {
        $cipherBytes[$index] = [Convert]::ToByte($ProtectedValue.Substring($index * 2, 2), 16)
    }
    Add-Type -AssemblyName System.Security -ErrorAction Stop
    $plainBytes = [Security.Cryptography.ProtectedData]::Unprotect(
        $cipherBytes, $null, [Security.Cryptography.DataProtectionScope]::CurrentUser
    )
    try { return [Text.Encoding]::Unicode.GetString($plainBytes) }
    finally { [Array]::Clear($plainBytes, 0, $plainBytes.Length) }
}

function Get-MonitorConfig {
    $config = [ordered]@{
        WebhookUrl              = ''
        ComputerName            = ''
        DiagnosticsStaleMinutes = $DiagnosticsStaleMinutes
        StallMinutes            = $StallMinutes
        ReminderMinutes         = $ReminderMinutes
        AutoUpdateEnabled       = $true
        NotifyItEmailEnabled    = $true
        SafeRecoveryEnabled     = $true
        StallRestartEnabled     = $false
        StallRestartMinutes     = 30
        UpdateTime              = '04:15'
        ForcedSyncEnabled       = $true
        ForcedSyncTime          = '05:00'
        ForcedSyncTimeZone      = 'SE Asia Standard Time'
        ForcedSyncCatchUpHours  = 3
        Repository              = $script:DefaultRepository
    }

    $script:ConfigReadError = ''
    $webhookError = ''
    # Missing counts as unreadable: the installer always writes config.json, and a writer that deletes
    # before it moves leaves it missing for a moment (the read retries cover that moment).
    try {
        $raw = Read-MonitorJsonFile -Path $ConfigPath
        if ($null -eq $raw) { throw 'config.json is empty.' }
        if ($null -ne $raw.DiagnosticsStaleMinutes) { $config.DiagnosticsStaleMinutes = [int]$raw.DiagnosticsStaleMinutes }
        if ($null -ne $raw.StallMinutes) { $config.StallMinutes = [int]$raw.StallMinutes }
        if ($null -ne $raw.ReminderMinutes) { $config.ReminderMinutes = [int]$raw.ReminderMinutes }
        if ($null -ne $raw.ComputerName) { $config.ComputerName = [string]$raw.ComputerName }
        if ($null -ne $raw.AutoUpdateEnabled) { $config.AutoUpdateEnabled = [bool]$raw.AutoUpdateEnabled }
        if ($null -ne $raw.NotifyItEmailEnabled) { $config.NotifyItEmailEnabled = [bool]$raw.NotifyItEmailEnabled }
        if ($null -ne $raw.SafeRecoveryEnabled) { $config.SafeRecoveryEnabled = [bool]$raw.SafeRecoveryEnabled }
        if ($null -ne $raw.StallRestartEnabled) { $config.StallRestartEnabled = [bool]$raw.StallRestartEnabled }
        if ($null -ne $raw.StallRestartMinutes) { $config.StallRestartMinutes = [Math]::Min(240, [Math]::Max(15, [int]$raw.StallRestartMinutes)) }
        foreach ($name in @('UpdateTime', 'ForcedSyncTime')) {
            if ([string]$raw.$name -match '^([01]\d|2[0-3]):[0-5]\d$') { $config[$name] = [string]$raw.$name }
        }
        if ($null -ne $raw.ForcedSyncEnabled) { $config.ForcedSyncEnabled = [bool]$raw.ForcedSyncEnabled }
        if (-not [string]::IsNullOrWhiteSpace([string]$raw.ForcedSyncTimeZone)) { $config.ForcedSyncTimeZone = [string]$raw.ForcedSyncTimeZone }
        if ($null -ne $raw.ForcedSyncCatchUpHours) { $config.ForcedSyncCatchUpHours = [Math]::Min(12, [Math]::Max(0, [int]$raw.ForcedSyncCatchUpHours)) }
        if ($null -ne $raw.Repository) { $config.Repository = [string]$raw.Repository }
        if (-not [string]::IsNullOrWhiteSpace([string]$raw.WebhookUrl)) {
            $config.WebhookUrl = [string]$raw.WebhookUrl
        }
        elseif (-not [string]::IsNullOrWhiteSpace([string]$raw.WebhookUrlProtected)) {
            # A secret this Windows user cannot decrypt (password reset, copied profile) is not a torn
            # config: the other settings apply, the webhook stays empty and is read again next cycle.
            try { $config.WebhookUrl = Get-ProtectedStringPlainText -ProtectedValue ([string]$raw.WebhookUrlProtected); $webhookError = '' }
            catch { $webhookError = $_.Exception.Message }
        }
        if ($webhookError -and -not $script:WebhookUnreadable) {
            Write-MonitorLog "ERROR the saved webhook cannot be decrypted by this Windows user; alerts and forced sync reports wait until it is entered again: $webhookError"
        }
        elseif (-not $webhookError -and $script:WebhookUnreadable) { Write-MonitorLog 'INFO the saved webhook can be read again.' }
        $script:WebhookUnreadable = [bool]$webhookError
    }
    catch {
        # A torn or hand-edited config must not empty the webhook or turn auto-update back on:
        # keep the last good settings (none yet: defaults with auto-update off) and raise
        # Alert.ConfigUnreadable through the check.
        $script:ConfigReadError = $_.Exception.Message
        Write-MonitorLog "ERROR config could not be read; keeping the last good settings: $script:ConfigReadError"
        if ($script:LastGoodConfig) { $config = [ordered]@{} + $script:LastGoodConfig }
        else { $config.AutoUpdateEnabled = $false }
    }

    if (-not $script:ConfigReadError) { $script:LastGoodConfig = [ordered]@{} + $config }
    if (-not [string]::IsNullOrWhiteSpace($WebhookUrl)) { $config.WebhookUrl = $WebhookUrl }
    if ($config.StallMinutes -lt 1) { $config.StallMinutes = 1 }
    if ($config.ReminderMinutes -lt 0) { $config.ReminderMinutes = 0 }
    if ($config.DiagnosticsStaleMinutes -lt 5) { $config.DiagnosticsStaleMinutes = 5 }
    return $config
}

if ($EnableItEmail -and $DisableItEmail) { throw 'Choose only one IT email setting.' }
if ($EnableItEmail -or $DisableItEmail) {
    if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "Monitor config is missing: $ConfigPath" }
    # Same lock as the dashboard helper's settings writes, so two writers cannot lose a change.
    $settingsMutex = New-Object Threading.Mutex($false, ('Local\OneDriveSyncMonitorSettings-' + [Security.Principal.WindowsIdentity]::GetCurrent().User.Value))
    $settingsLocked = $false
    try {
        try { $settingsLocked = $settingsMutex.WaitOne(15000) } catch [Threading.AbandonedMutexException] { $settingsLocked = $true }
        if (-not $settingsLocked) { throw 'Settings are being changed by another window; try again.' }
        $preference = Read-MonitorJsonFile -Path $ConfigPath
        $preference | Add-Member -NotePropertyName NotifyItEmailEnabled -NotePropertyValue ([bool]$EnableItEmail) -Force
        $temporary = $ConfigPath + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
        [IO.File]::WriteAllText($temporary, ($preference | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding($true)))
        [IO.File]::Replace($temporary, $ConfigPath, [NullString]::Value)
    }
    finally { if ($settingsLocked) { $settingsMutex.ReleaseMutex() }; $settingsMutex.Dispose() }
    Write-Host ("IT email notifications: " + $(if ($EnableItEmail) { 'enabled' } else { 'disabled' }))
    return
}

function ConvertTo-MonitorVersion {
    param([string]$Tag)
    if ([string]::IsNullOrWhiteSpace($Tag)) { return $null }
    $match = [regex]::Match($Tag, '(?<major>\d+)\.(?<minor>\d+)(?:\.(?<patch>\d+))?')
    if (-not $match.Success) { return $null }
    try {
        return [Version]::new(
            [int]$match.Groups['major'].Value,
            [int]$match.Groups['minor'].Value,
            [int]$(if ($match.Groups['patch'].Success) { $match.Groups['patch'].Value } else { '0' })
        )
    }
    catch { return $null }
}

$script:GhTimeoutSeconds = 30
$script:GhDownloadTimeoutSeconds = 120

function Invoke-GhCli {
    # Runs gh with no prompts and kills it at the timeout, so a hung gh never blocks the monitor loop.
    param([Parameter(Mandatory = $true)][string]$GhPath,
        [Parameter(Mandatory = $true)][string[]]$Arguments,
        [int]$TimeoutSeconds = $script:GhTimeoutSeconds)
    if (@($Arguments | Where-Object { $_ -match '["\r\n]|\\$' }).Count) { throw 'Unsafe gh argument.' }
    $startInfo = New-Object Diagnostics.ProcessStartInfo $GhPath
    $startInfo.Arguments = @($Arguments | ForEach-Object { '"' + $_ + '"' }) -join ' '
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $startInfo.EnvironmentVariables['GH_PROMPT_DISABLED'] = '1'
    $startInfo.EnvironmentVariables['GH_NO_UPDATE_NOTIFIER'] = '1'
    $command = 'gh ' + ($Arguments[0..1] -join ' ')
    $process = [Diagnostics.Process]::Start($startInfo)
    try {
        $output = $process.StandardOutput.ReadToEndAsync()
        $errorOutput = $process.StandardError.ReadToEndAsync()
        if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
            try { $process.Kill() } catch { }
            throw "$command timed out after $TimeoutSeconds s"
        }
        $process.WaitForExit()
        if ($process.ExitCode -ne 0) {
            $reason = @(([string]$errorOutput.Result) -split "`r?`n" | Where-Object { $_.Trim() }) | Select-Object -First 1
            throw "$command exited with code $($process.ExitCode): $reason"
        }
        return [string]$output.Result
    }
    finally { $process.Dispose() }
}

function Get-GhCliPath {
    # Returns gh.exe only when GitHub signed it and it is signed in to github.com; otherwise throws why not.
    $path = @(@(Get-Command gh.exe -CommandType Application -ErrorAction SilentlyContinue | ForEach-Object { $_.Source }) +
        (Join-Path $env:ProgramFiles 'GitHub CLI\gh.exe') | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) }) | Select-Object -First 1
    if (-not $path) { throw 'gh is not installed' }
    $signature = Get-AuthenticodeSignature -LiteralPath $path
    if ($signature.Status -ne 'Valid' -or [string]$signature.SignerCertificate.Subject -notmatch '(^|,\s*)O="GitHub, Inc\."(\s*,|$)') {
        throw "gh is not signed by GitHub: $path"
    }
    try { Invoke-GhCli -GhPath $path -Arguments @('auth', 'status', '--hostname', 'github.com') | Out-Null }
    catch { throw "gh is not signed in to github.com: $($_.Exception.Message)" }
    return $path
}

function Get-LatestReleaseInfo {
    param([Parameter(Mandatory = $true)][string]$Repository, [string]$GhPath = '')
    if ($Repository -cnotmatch '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$') { throw "Invalid GitHub repository: $Repository" }
    if ($GhPath) {
        # Same shape as the REST answer, so the rest of the update code does not care which channel was used.
        $release = Invoke-GhCli -GhPath $GhPath -Arguments @('release', 'view', '--repo', $Repository, '--json', 'tagName,assets') | ConvertFrom-Json
        return [pscustomobject]@{
            tag_name = [string]$release.tagName
            assets   = @($release.assets | ForEach-Object { [pscustomobject]@{ name = [string]$_.name; browser_download_url = [string]$_.url } })
        }
    }
    $uri = "https://api.github.com/repos/$Repository/releases/latest"
    $headers = @{ Accept = 'application/vnd.github+json'; 'User-Agent' = "$script:MonitorName/$script:MonitorVersion" }
    return Invoke-RestMethod -Uri $uri -Headers $headers -Method Get -TimeoutSec 15
}

function Test-CertificateBackupConfigured {
    param([Parameter(Mandatory = $true)][string]$MonitorConfigPath)
    $cloudConfigPath = Join-Path (Split-Path -Parent $MonitorConfigPath) 'cloud-backup.json'
    if (-not (Test-Path -LiteralPath $cloudConfigPath -PathType Leaf)) { return $false }
    try {
        $cloudConfig = Get-Content -LiteralPath $cloudConfigPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        return ($cloudConfig.AuthMode -eq 'Certificate')
    }
    catch {
        # An unreadable cloud config may contain a certificate credential. Fail closed.
        return $true
    }
}

function Get-UpdateReleaseAssets {
    param([Parameter(Mandatory = $true)]$Release,
        [Parameter(Mandatory = $true)][Version]$ReleaseVersion,
        [ValidateSet('Standard','MultiLibrary')][string]$PackageVariant = 'Standard')
    $zipName = if ($PackageVariant -eq 'MultiLibrary') {
        "OneDriveSyncMonitor-MultiLibrary-AllInOne-v$ReleaseVersion.zip"
    } else { "OneDriveSyncMonitor-Setup-v$ReleaseVersion.zip" }
    $zip = @($Release.assets | Where-Object { $_.name -eq $zipName }) | Select-Object -First 1
    $checksum = @($Release.assets | Where-Object { $_.name -eq ($zipName + '.sha256') }) | Select-Object -First 1
    if ($null -eq $zip -or [string]::IsNullOrWhiteSpace([string]$zip.browser_download_url)) {
        throw "Latest release does not contain $zipName."
    }
    if ($null -eq $checksum -or [string]::IsNullOrWhiteSpace([string]$checksum.browser_download_url)) {
        throw "Latest release does not contain $zipName.sha256."
    }
    return [pscustomobject]@{ Zip = $zip; Checksum = $checksum }
}

function Start-ReleaseUpdate {
    param(
        [Parameter(Mandatory = $true)]$Release,
        [Parameter(Mandatory = $true)][string]$Repository,
        [Parameter(Mandatory = $true)][Version]$ReleaseVersion,
        [ValidateSet('Standard','MultiLibrary')][string]$PackageVariant = 'Standard',
        [string]$GhPath = ''
    )
    $assets = Get-UpdateReleaseAssets -Release $Release -ReleaseVersion $ReleaseVersion -PackageVariant $PackageVariant
    $asset = $assets.Zip
    $checksumAsset = $assets.Checksum

    $updater = Join-Path $PSScriptRoot 'Update-OneDriveSyncMonitor.ps1'
    if (-not (Test-Path -LiteralPath $updater)) { throw "Updater is missing: $updater" }
    $installPath = Split-Path -Parent $updater
    $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $tag=[string]$Release.tag_name
    if($tag -cnotmatch '^v?\d+\.\d+\.\d+$' -or $Repository -cnotmatch '^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$' -or
       $updater -match '[\r\n"]' -or $installPath -match '[\r\n"]' -or $powershell -match '[\r\n"]'){
        throw 'Release update arguments are unsafe.'
    }

    $stagePath = $null
    try {
        if ($GhPath) {
            # The updater accepts a local package only directly inside a staging folder named like its own,
            # and removes that folder when it finishes.
            $stagePath = Join-Path $installPath ('.OneDriveSyncMonitor-update-' + [guid]::NewGuid().ToString('N'))
            New-Item -ItemType Directory -Path $stagePath -Force | Out-Null
            Invoke-GhCli -GhPath $GhPath -TimeoutSeconds $script:GhDownloadTimeoutSeconds -Arguments @('release', 'download', $tag, '--repo', $Repository,
                '--pattern', [string]$asset.name, '--pattern', [string]$checksumAsset.name, '--dir', $stagePath) | Out-Null
            $checksumText = [IO.File]::ReadAllText((Join-Path $stagePath ([string]$checksumAsset.name)))
            $source = '-PackagePath "{0}"' -f (Join-Path $stagePath ([string]$asset.name))
        }
        else {
            $url=[string]$asset.browser_download_url
            $uri=$null
            if($url -match '[\s"]' -or -not [Uri]::TryCreate($url,[UriKind]::Absolute,[ref]$uri) -or
               $uri.Scheme -ne 'https' -or $uri.Host -notin @('github.com','objects.githubusercontent.com') -or $uri.UserInfo){
                throw 'Release update arguments are unsafe.'
            }
            $checksumResponse = Invoke-WebRequest -Uri ([string]$checksumAsset.browser_download_url) -Headers @{ 'User-Agent' = $script:MonitorName } -UseBasicParsing -TimeoutSec 15
            $checksumText = if ($checksumResponse.Content -is [byte[]]) {
                [Text.Encoding]::UTF8.GetString($checksumResponse.Content)
            }
            else {
                [string]$checksumResponse.Content
            }
            $source = '-DownloadUrl "{0}"' -f $url
        }
        $expectedHashMatch = [regex]::Match($checksumText, '(?i)\b[0-9a-f]{64}\b')
        if (-not $expectedHashMatch.Success) { throw 'Latest release checksum is invalid or missing.' }

        $arguments='-NoProfile -ExecutionPolicy Bypass -File "{0}" -Repository "{1}" -ReleaseTag "{2}" {3} -ExpectedSha256 {4} -InstallPath "{5}" -MonitorPid {6} -PowerShellPath "{7}" -PackageVariant {8}' -f `
            $updater,$Repository,$tag,$source,$expectedHashMatch.Value,$installPath,$PID,$powershell,$PackageVariant
        Start-Process -FilePath $powershell -ArgumentList $arguments -WindowStyle Hidden -ErrorAction Stop | Out-Null
    }
    catch {
        if ($stagePath) { Remove-Item -LiteralPath $stagePath -Recurse -Force -ErrorAction SilentlyContinue }
        throw
    }
    Write-MonitorLog "INFO update started: current=$script:MonitorVersion target=$ReleaseVersion tag=$($Release.tag_name)"
    return $true
}

function Save-UpdateStatus {
    # update-status.json holds the latest update decision. AttemptUtc and TargetVersion change only
    # when an install is attempted, so a later UpToDate or Deferred record keeps the back-off facts.
    param($Prior, [Parameter(Mandatory = $true)][hashtable]$Change)
    $record = [ordered]@{ CheckedUtc = ''; AttemptUtc = ''; Trigger = ''; CurrentVersion = ''; TargetVersion = ''; Result = ''; Detail = '' }
    if ($Prior) { foreach ($name in @($record.Keys)) { if ($null -ne $Prior.$name) { $record[$name] = [string]$Prior.$name } } }
    $record.CurrentVersion = $script:MonitorVersion
    foreach ($name in $Change.Keys) { $record[$name] = $Change[$name] }
    Save-MonitorJson -Path $script:UpdateStatusPath -Value $record
    return [pscustomobject]$record
}

function Invoke-LatestReleaseUpdate {
    param([Parameter(Mandatory = $true)]$Config, [string]$GhPath = '', [Parameter(Mandatory = $true)][string]$Trigger,
        $Status, [DateTime]$NowUtc = [DateTime]::UtcNow, [hashtable]$Attempt = @{})
    Write-MonitorLog "INFO update check via $(if ($GhPath) { 'gh' } else { 'https' })"
    $release = Get-LatestReleaseInfo -Repository ([string]$Config.Repository) -GhPath $GhPath
    $releaseVersion = ConvertTo-MonitorVersion -Tag ([string]$release.tag_name)
    $currentVersion = ConvertTo-MonitorVersion -Tag $script:MonitorVersion
    if ($null -eq $releaseVersion -or $null -eq $currentVersion) {
        throw "invalid version (current=$script:MonitorVersion, latest=$($release.tag_name))"
    }
    $checked = @{ CheckedUtc = $NowUtc.ToString('o'); Trigger = $Trigger }
    if ($releaseVersion -le $currentVersion) {
        Write-MonitorLog "INFO update check: current=$script:MonitorVersion, latest=$($release.tag_name), no update"
        Save-UpdateStatus $Status ($checked + @{ Result = 'UpToDate'; Detail = "Version $script:MonitorVersion is the latest release." }) | Out-Null
        return $false
    }
    $target = [string]$releaseVersion
    $lastAttempt = ConvertTo-MonitorUtcDateTime $Status.AttemptUtc
    # An attempt that worked would be running now, so an earlier attempt at this target failed.
    if ($Trigger -ne 'Manual' -and [string]$Status.TargetVersion -eq $target -and $null -ne $lastAttempt -and ($NowUtc - $lastAttempt).TotalHours -lt 6) {
        $detail = 'The update to {0} failed at {1:u}; it is retried automatically after {2:u}.' -f $target, $lastAttempt, $lastAttempt.AddHours(6)
        Write-MonitorLog "INFO update not retried: $detail"
        Save-UpdateStatus $Status ($checked + @{ Result = 'Failed'; Detail = $detail }) | Out-Null
        return $false
    }
    $Attempt.Target = $target
    $variant = if (Test-Path -LiteralPath (Join-Path (Split-Path -Parent $ConfigPath) 'libraries\status.json') -PathType Leaf) { 'MultiLibrary' } else { 'Standard' }
    Save-UpdateStatus $Status ($checked + @{ AttemptUtc = $NowUtc.ToString('o'); TargetVersion = $target; Result = 'Updating'; Detail = "Installing $target." }) | Out-Null
    return Start-ReleaseUpdate -Release $release -Repository ([string]$Config.Repository) -ReleaseVersion $releaseVersion -PackageVariant $variant -GhPath $GhPath
}

function Invoke-SelfUpdateCheck {
    # One check through gh, then https. Returns $true when the updater was started (the monitor then exits).
    param([Parameter(Mandatory = $true)]$Config, [Parameter(Mandatory = $true)][ValidateSet('Start', 'Schedule', 'Manual')][string]$Trigger,
        $Status, [DateTime]$NowUtc = [DateTime]::UtcNow)
    $attempt = @{ Target = '' }
    $channel = @{ Config = $Config; Trigger = $Trigger; Status = $Status; NowUtc = $NowUtc; Attempt = $attempt }
    try {
        # gh gives an authenticated channel (no anonymous rate limit, works for a private repository).
        # Any gh problem falls back to the anonymous https path in this same check.
        $ghPath = ''
        try { $ghPath = Get-GhCliPath }
        catch {
            # Not installing gh is a normal choice; a broken or signed-out gh is worth a warning.
            $level = if ($_.Exception.Message -eq 'gh is not installed') { 'INFO' } else { 'WARN' }
            Write-MonitorLog "$level update via gh unavailable; using https: $($_.Exception.Message)"
        }
        if ($ghPath) {
            try { return Invoke-LatestReleaseUpdate @channel -GhPath $ghPath }
            catch { Write-MonitorLog "WARN update via gh failed; using https: $($_.Exception.Message)" }
        }
        return Invoke-LatestReleaseUpdate @channel
    }
    catch {
        Write-MonitorLog "WARN update check failed: $($_.Exception.Message)"
        $failed = @{ CheckedUtc = $NowUtc.ToString('o'); Trigger = $Trigger; Result = 'Failed'; Detail = $_.Exception.Message }
        if ($attempt.Target) { $failed += @{ AttemptUtc = $NowUtc.ToString('o'); TargetVersion = $attempt.Target } }
        Save-UpdateStatus $Status $failed | Out-Null
        return $false
    }
}

function Get-DailySlot {
    # Today's HH:mm in the forced-sync time zone, as UTC, with its run id (yyyyMMdd-HHmm local time).
    param([DateTime]$NowUtc, [string]$Time, [string]$TimeZoneId)
    try { $zone = [TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId) }
    catch { $zone = [TimeZoneInfo]::CreateCustomTimeZone('UTC+07', [TimeSpan]::FromHours(7), 'UTC+07', 'UTC+07') }
    $local = [TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::SpecifyKind($NowUtc, 'Utc'), $zone)
    $slot = [DateTime]::SpecifyKind($local.Date, 'Unspecified') + [TimeSpan]::ParseExact($Time, 'hh\:mm', [Globalization.CultureInfo]::InvariantCulture)
    return [pscustomobject]@{
        Utc = [TimeZoneInfo]::ConvertTimeToUtc($slot, $zone)
        Id  = $slot.ToString('yyyyMMdd-HHmm', [Globalization.CultureInfo]::InvariantCulture)
    }
}

function Read-ForcedSyncRecord {
    param([string]$LibrariesRoot = $script:LibrariesRoot)
    return Read-MonitorJsonOrNull -Path (Join-Path $LibrariesRoot 'forced-sync.json')
}

function Test-ForcedSyncActive {
    # A forced sync that is really running: Running, heartbeat under 5 minutes old, deadline ahead.
    param($Record, [DateTime]$NowUtc)
    if ([string]$Record.Status -ne 'Running') { return $false }
    $heartbeat = ConvertTo-MonitorUtcDateTime $Record.HeartbeatUtc
    $deadline = ConvertTo-MonitorUtcDateTime $Record.DeadlineUtc
    return ($null -ne $heartbeat -and ($NowUtc - $heartbeat).TotalMinutes -lt 5 -and $null -ne $deadline -and $deadline -gt $NowUtc)
}

function Invoke-UpdatePolicy {
    # When to check for an update: once at monitor start, daily at UpdateTime, and whenever
    # update.request appears. Every decision is recorded in update-status.json.
    # Returns $true when the updater was started (the monitor then exits).
    param([Parameter(Mandatory = $true)]$Config, [DateTime]$NowUtc = [DateTime]::UtcNow)
    $status = Read-MonitorJsonOrNull -Path $script:UpdateStatusPath
    if ([string]$status.Result -eq 'Updating') {
        $attemptUtc = ConvertTo-MonitorUtcDateTime $status.AttemptUtc
        $age = if ($null -ne $attemptUtc) { ($NowUtc - $attemptUtc).TotalMinutes } else { [double]::MaxValue }
        # The updater is still verifying the new monitor; it writes the final result.
        if ($age -lt 10) { $script:UpdateStartPending = $false }
        if ($age -le 15) { return $false }
        if ([string]$status.TargetVersion -eq [string](ConvertTo-MonitorVersion $script:MonitorVersion)) {
            $status = Save-UpdateStatus $status @{ Result = 'UpToDate'; Detail = "Version $script:MonitorVersion is running." }
        }
        else {
            $status = Save-UpdateStatus $status @{ Result = 'Failed'; Detail = "The update to $($status.TargetVersion) did not finish; version $script:MonitorVersion is still running." }
            Write-MonitorLog "WARN $($status.Detail)"
        }
    }

    $certificate = Test-CertificateBackupConfigured -MonitorConfigPath $ConfigPath
    $automatic = [bool]$Config.AutoUpdateEnabled -and -not $certificate -and -not [string]::IsNullOrWhiteSpace([string]$Config.Repository)
    if (-not $automatic -and $script:UpdateStartPending) {
        if ($certificate -and $Config.AutoUpdateEnabled) { Write-MonitorLog 'WARN automatic code updates are disabled while certificate backup is configured; install only an IT-verified release.' }
        $script:UpdateStartPending = $false
    }
    $trigger = ''
    if (Test-Path -LiteralPath $script:UpdateRequestPath -PathType Leaf) { $trigger = 'Manual' }
    # The installer deferred a manual update (a forced sync began during the download): still owed.
    elseif ($status.Result -eq 'Deferred' -and $status.Trigger -eq 'Manual') { $trigger = 'Manual' }
    elseif ($script:UpdateStartPending) { $trigger = 'Start' }
    elseif ($automatic) {
        $slot = (Get-DailySlot -NowUtc $NowUtc -Time ([string]$Config.UpdateTime) -TimeZoneId ([string]$Config.ForcedSyncTimeZone)).Utc
        $checked = ConvertTo-MonitorUtcDateTime $status.CheckedUtc
        # A check after today's slot uses it up, unless it was an automatic check deferred by a forced
        # sync. That one is retried only until 06:30, so an update never lands as engineers start work
        # after the forced sync; later it waits for the next UpdateTime.
        $retrying = $null -ne $checked -and $status.Result -eq 'Deferred' -and $status.Trigger -in @('Schedule', 'Start') -and
            $NowUtc -lt (Get-DailySlot -NowUtc $checked -Time '06:30' -TimeZoneId ([string]$Config.ForcedSyncTimeZone)).Utc
        $slotUsed = $null -ne $checked -and $checked -ge $slot -and -not $retrying
        if ($NowUtc -ge $slot -and -not $slotUsed) { $trigger = 'Schedule' }
    }
    if (-not $trigger) { return $false }

    $decided = @{ CheckedUtc = $NowUtc.ToString('o'); Trigger = $trigger }
    $record = Read-ForcedSyncRecord
    # A record that exists but cannot be read may be a run in progress.
    $deferral = if ($null -eq $record -and (Test-Path -LiteralPath (Join-Path $script:LibrariesRoot 'forced-sync.json') -PathType Leaf)) {
            'forced-sync.json cannot be read; the update check waits until it can.'
        }
        elseif (Test-ForcedSyncActive -Record $record -NowUtc $NowUtc) { 'A forced sync is running; the update check waits until it finishes.' }
    if ($deferral) {
        Write-MonitorLog "INFO update check ($trigger) deferred: $deferral"
        # A deferred start check is retried like the daily one, until 06:30.
        if ($trigger -eq 'Start') { $script:UpdateStartPending = $false }
        Save-UpdateStatus $status ($decided + @{ Result = 'Deferred'; Detail = $deferral }) | Out-Null
        return $false
    }
    if ($trigger -eq 'Manual') { Remove-Item -LiteralPath $script:UpdateRequestPath -Force -ErrorAction SilentlyContinue }
    if ($trigger -eq 'Start') { $script:UpdateStartPending = $false }
    $refusal = if ($certificate) { 'Updates are off while certificate backup is configured; install an IT-verified release by hand.' }
        elseif ([string]::IsNullOrWhiteSpace([string]$Config.Repository)) { 'No GitHub repository is configured.' }
    if ($refusal) {
        Write-MonitorLog "WARN update request refused: $refusal"
        Save-UpdateStatus $status ($decided + @{ Result = 'Failed'; Detail = $refusal }) | Out-Null
        return $false
    }
    Write-MonitorLog "INFO update check ($trigger)"
    return Invoke-SelfUpdateCheck -Config $Config -Trigger $trigger -Status $status -NowUtc $NowUtc
}

function Read-KeyValueLog {
    param([Parameter(Mandatory = $true)][string]$Path)
    $values = @{}
    foreach ($line in @(Get-Content -LiteralPath $Path -ErrorAction Stop)) {
        if ($line -match '^\s*([^=\s]+)\s*=\s*(.*?)\s*$') {
            $key = $Matches[1]
            $value = $Matches[2].Trim()
            $number = 0L
            if ([long]::TryParse($value, [Globalization.NumberStyles]::Integer, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
                $values[$key] = $number
            }
            else {
                $values[$key] = $value
            }
        }
    }
    return $values
}

function Get-LongValue {
    param($Map, [string]$Name)
    if ($null -eq $Map -or -not $Map.ContainsKey($Name)) { return 0L }
    $value = 0L
    if ([long]::TryParse([string]$Map[$Name], [Globalization.NumberStyles]::Integer, [Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
        return $value
    }
    return 0L
}

function Get-ObjectLongValue {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return 0L }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property) { return 0L }
    $value = 0L
    if ([long]::TryParse([string]$property.Value, [Globalization.NumberStyles]::Integer, [Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
        return $value
    }
    return 0L
}

function Get-StringValue {
    param($Map, [string]$Name)
    if ($null -eq $Map -or -not $Map.ContainsKey($Name)) { return '' }
    return [string]$Map[$Name]
}

function Get-RegistryPropertyValue {
    param($Properties, [string]$Name)
    if ($null -eq $Properties) { return $null }
    $property = $Properties.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
}

function Get-OneDriveAccounts {
    $accounts = @()
    $registryRoot = 'HKCU:\Software\Microsoft\OneDrive\Accounts'

    if (Test-Path -LiteralPath $registryRoot) {
        foreach ($key in @(Get-ChildItem -LiteralPath $registryRoot -ErrorAction SilentlyContinue)) {
            try {
                $properties = Get-ItemProperty -LiteralPath $key.PSPath -ErrorAction Stop
                $folder = [string](Get-RegistryPropertyValue -Properties $properties -Name 'UserFolder')
                if (-not [string]::IsNullOrWhiteSpace($folder)) {
                    $businessAccount = [string](Get-RegistryPropertyValue -Properties $properties -Name 'Business') -eq '1'
                    $logDirectory = Join-Path $env:LOCALAPPDATA ("Microsoft\OneDrive\logs\{0}" -f $key.PSChildName)
                    $hasDiagnosticsDirectory = Test-Path -LiteralPath $logDirectory
                    # Personal accounts can remain as stale registry entries after sign-out.
                    # Keep them only when their OneDrive log directory still exists.
                    if ($businessAccount -or $hasDiagnosticsDirectory) {
                        $accounts += [pscustomobject]@{
                            Name       = $key.PSChildName
                            Root       = $folder
                            Properties = $properties
                        }
                    }
                }
            }
            catch {
                Write-MonitorLog "WARN cannot read OneDrive registry account $($key.PSChildName): $($_.Exception.Message)"
            }
        }
    }

    # Fallback for machines where the account registry key is not populated yet. Not when the key
    # exists: an unlinked account leaves the variable this process inherited at logon.
    if (Test-Path -LiteralPath $registryRoot) { return $accounts }
    foreach ($environmentName in @('OneDriveCommercial', 'OneDriveConsumer', 'OneDrive')) {
        $folder = [Environment]::GetEnvironmentVariable($environmentName)
        if ([string]::IsNullOrWhiteSpace($folder)) { continue }
        $alreadyConfigured = @($accounts | Where-Object { $_.Root -eq $folder }).Count -gt 0
        if (-not $alreadyConfigured) {
            $accounts += [pscustomobject]@{
                Name       = $environmentName
                Root       = $folder
                Properties = $null
            }
        }
    }

    return $accounts
}

function New-MonitorIssue {
    param(
        [Parameter(Mandatory = $true)][string]$Code,
        [Parameter(Mandatory = $true)][ValidateSet('Warning', 'Critical')][string]$Severity,
        [string]$Account,
        [Parameter(Mandatory = $true)][string]$Message
    )
    return [pscustomobject]@{
        Code     = $Code
        Severity = $Severity
        Account  = $Account
        Message  = $Message
    }
}

function Get-DiagnosticsTimestampUtc {
    param([hashtable]$Diagnostics, [DateTime]$FallbackUtc)
    $raw = Get-StringValue -Map $Diagnostics -Name 'timeUtc'
    if (-not [string]::IsNullOrWhiteSpace($raw)) {
        $parsed = [DateTime]::MinValue
        $styles = [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal
        if ([DateTime]::TryParse($raw, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) {
            return $parsed.ToUniversalTime()
        }
    }
    return $FallbackUtc
}

function ConvertTo-MonitorUtcDateTime {
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [DateTime]) { return $Value.ToUniversalTime() }
    if ($Value -is [DateTimeOffset]) { return $Value.UtcDateTime }
    if ([string]::IsNullOrWhiteSpace([string]$Value)) { return $null }
    $parsed = [DateTime]::MinValue
    if ([DateTime]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::RoundtripKind, [ref]$parsed)) {
        return $parsed.ToUniversalTime()
    }
    return $null
}

function Get-AccountSnapshot {
    param(
        [Parameter(Mandatory = $true)]$Account
    )

    $logDirectory = Join-Path $env:LOCALAPPDATA ("Microsoft\OneDrive\logs\{0}" -f $Account.Name)
    $diagnosticsPath = Join-Path $logDirectory 'SyncDiagnostics.log'
    $diagnostics = @{}
    $diagnosticsExists = Test-Path -LiteralPath $diagnosticsPath
    $diagnosticsReadable = $false
    $diagnosticsLastWriteUtc = [DateTime]::MinValue

    if ($diagnosticsExists) {
        try {
            $diagnosticsFile = Get-Item -LiteralPath $diagnosticsPath -ErrorAction Stop
            $diagnosticsLastWriteUtc = $diagnosticsFile.LastWriteTimeUtc
            $diagnostics = Read-KeyValueLog -Path $diagnosticsPath
            $diagnosticsReadable = $diagnostics.ContainsKey('numLocalChanges') -and $diagnostics.ContainsKey('syncStallDetected')
        }
        catch {
            Write-MonitorLog "WARN cannot read $diagnosticsPath : $($_.Exception.Message)"
        }
    }

    $nowUtc = [DateTime]::UtcNow
    $diagnosticsAge = $null
    if ($diagnosticsLastWriteUtc -ne [DateTime]::MinValue) {
        $diagnosticsAge = [math]::Max(0, [math]::Round(($nowUtc - $diagnosticsLastWriteUtc).TotalMinutes, 1))
    }

    $snapshot = [ordered]@{
        Name                  = $Account.Name
        Root                  = $Account.Root
        RootExists            = (Test-Path -LiteralPath $Account.Root)
        DiagnosticsPath       = $diagnosticsPath
        DiagnosticsExists     = $diagnosticsExists
        DiagnosticsReadable   = $diagnosticsReadable
        DiagnosticsAgeMinutes = $diagnosticsAge
        DiagnosticsUtc        = if ($diagnosticsExists) { (Get-DiagnosticsTimestampUtc -Diagnostics $diagnostics -FallbackUtc $diagnosticsLastWriteUtc).ToString('o') } else { $null }
        OnlineStatus          = [string](Get-RegistryPropertyValue -Properties $Account.Properties -Name 'GetOnlineStatus')
        LastSignInResult      = [string](Get-RegistryPropertyValue -Properties $Account.Properties -Name 'LastSignInResult')
        ErrorCounters         = [ordered]@{
            FailedUploads  = Get-LongValue -Map $diagnostics -Name 'numFileFailedUploads'
            FailedDownloads = Get-LongValue -Map $diagnostics -Name 'numFileFailedDownloads'
            Warnings       = Get-LongValue -Map $diagnostics -Name 'numFileInWarning'
            UploadErrors   = Get-LongValue -Map $diagnostics -Name 'numUploadErrorsReported'
            RealizerErrors = Get-LongValue -Map $diagnostics -Name 'numRealizerErrorsReported'
            SyncStall      = Get-LongValue -Map $diagnostics -Name 'syncStallDetected'
            ScanStall      = Get-LongValue -Map $diagnostics -Name 'scanStateStallDetected'
        }
        Progress              = [ordered]@{
            PendingChanges           = Get-LongValue -Map $diagnostics -Name 'numLocalChanges'
            SyncProgressState         = Get-LongValue -Map $diagnostics -Name 'syncProgressState'
            FilesUploaded             = Get-LongValue -Map $diagnostics -Name 'numFileUploads'
            FilesDownloaded           = Get-LongValue -Map $diagnostics -Name 'numFileDownloads'
            SuccessfulBytesUploaded   = Get-LongValue -Map $diagnostics -Name 'successfulBytesUploadedTotal'
            SuccessfulBytesDownloaded = Get-LongValue -Map $diagnostics -Name 'successfulBytesDownloadedTotal'
            # Bytes of the transfers in flight: a large file moves these long before it completes.
            BytesUploaded             = Get-LongValue -Map $diagnostics -Name 'BytesUploaded'
            BytesDownloaded           = Get-LongValue -Map $diagnostics -Name 'BytesDownloaded'
        }
        NoProgressSinceUtc    = $null
        NoCompletedSinceUtc   = $null
    }

    return [pscustomobject]$snapshot
}

function Get-PreviousAccount {
    param($State, [string]$Name)
    if ($null -eq $State -or $null -eq $State.Accounts) { return $null }
    $property = $State.Accounts.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
}

function Add-AccountIssues {
    param(
        [Parameter(Mandatory = $true)]$Snapshot,
        $PreviousSnapshot,
        [Parameter(Mandatory = $true)][int]$StaleMinutes,
        [Parameter(Mandatory = $true)][int]$StallMinutes,
        [Parameter(Mandatory = $true)][ref]$Issues,
        [double]$LiveOnlyStallHours = 12
    )

    if (-not $Snapshot.RootExists) {
        $Issues.Value += New-MonitorIssue -Code 'Account.RootMissing' -Severity Critical -Account $Snapshot.Name -Message "Sync folder is missing or inaccessible: $($Snapshot.Root)"
    }
    if (-not $Snapshot.DiagnosticsExists) {
        $Issues.Value += New-MonitorIssue -Code 'Account.DiagnosticsMissing' -Severity Warning -Account $Snapshot.Name -Message 'SyncDiagnostics.log is missing; OneDrive health cannot be verified.'
    }
    elseif ($Snapshot.DiagnosticsReadable -eq $false) {
        $Issues.Value += New-MonitorIssue -Code 'Account.DiagnosticsUnreadable' -Severity Warning -Account $Snapshot.Name -Message 'Diagnostics cannot be read or validated; health is unknown.'
    }
    elseif ($null -ne $Snapshot.DiagnosticsAgeMinutes -and $Snapshot.DiagnosticsAgeMinutes -gt $StaleMinutes -and $Snapshot.Progress.PendingChanges -gt 0) {
        $Issues.Value += New-MonitorIssue -Code 'Account.DiagnosticsStale' -Severity Warning -Account $Snapshot.Name -Message "OneDrive diagnostics have not changed for $($Snapshot.DiagnosticsAgeMinutes) minutes."
    }

    if ($Snapshot.Progress.PendingChanges -gt 0 -and $null -ne $PreviousSnapshot) {
        # Finished transfers are progress. Live byte counters are progress too (one 31 GB upload takes
        # hours), but only for LiveOnlyStallHours: an upload that keeps restarting moves the live
        # counters for ever and finishes nothing.
        $completedMoved = $false; $liveMoved = $false
        foreach ($fieldName in @('FilesUploaded', 'FilesDownloaded', 'SuccessfulBytesUploaded', 'SuccessfulBytesDownloaded')) {
            if ([long]$Snapshot.Progress.$fieldName -ne (Get-ObjectLongValue -Object $PreviousSnapshot.Progress -Name $fieldName)) { $completedMoved = $true; break }
        }
        foreach ($fieldName in @('BytesUploaded', 'BytesDownloaded')) {
            if ([long]$Snapshot.Progress.$fieldName -ne (Get-ObjectLongValue -Object $PreviousSnapshot.Progress -Name $fieldName)) { $liveMoved = $true; break }
        }
        $progressMoved = $completedMoved
        if (-not $completedMoved) {
            $completedSince = ConvertTo-MonitorUtcDateTime $PreviousSnapshot.NoCompletedSinceUtc
            if ($null -eq $completedSince -or $completedSince -gt [DateTime]::UtcNow) { $completedSince = [DateTime]::UtcNow }
            $Snapshot.NoCompletedSinceUtc = $completedSince.ToString('o')
            $liveHours = ([DateTime]::UtcNow - $completedSince).TotalHours
            if ($liveMoved -and $liveHours -lt $LiveOnlyStallHours) { $progressMoved = $true }
            elseif ($liveMoved) {
                $Issues.Value += New-MonitorIssue -Code 'Sync.NoProgress' -Severity Critical -Account $Snapshot.Name -Message "$($Snapshot.Progress.PendingChanges) local change(s) pending and no file finished for $([math]::Round($liveHours, 1)) hours although bytes are moving; a transfer may be restarting."
                $progressMoved = $true
            }
        }
        if (-not $progressMoved) {
            $sinceTime = ConvertTo-MonitorUtcDateTime $PreviousSnapshot.NoProgressSinceUtc
            if ($null -eq $sinceTime) { $sinceTime = [DateTime]::UtcNow }
            $Snapshot.NoProgressSinceUtc = $sinceTime.ToString('o')
            if ($null -ne $sinceTime) {
                $minutes = ([DateTime]::UtcNow - $sinceTime).TotalMinutes
                if ($minutes -ge $StallMinutes) {
                    $Issues.Value += New-MonitorIssue -Code 'Sync.NoProgress' -Severity Critical -Account $Snapshot.Name -Message "$($Snapshot.Progress.PendingChanges) local change(s) pending with no upload/download progress for $([math]::Round($minutes, 1)) minutes."
                }
            }
        }
    }

    # GetOnlineStatus is kept for the record only: no value of it is known to mean failure (a healthy,
    # signed-in OneDrive shows a number such as 2). A failed sign-in shows in LastSignInResult.
    if (-not [string]::IsNullOrWhiteSpace($Snapshot.LastSignInResult) -and $Snapshot.LastSignInResult -ne '0') {
        $Issues.Value += New-MonitorIssue -Code 'Account.SignIn' -Severity Critical -Account $Snapshot.Name -Message "OneDrive sign-in result is '$($Snapshot.LastSignInResult)'."
    }

    $counters = $Snapshot.ErrorCounters
    $previousCounters = if ($null -ne $PreviousSnapshot) { $PreviousSnapshot.ErrorCounters } else { $null }
    if ($counters.SyncStall -gt 0) {
        $Issues.Value += New-MonitorIssue -Code 'Sync.Stall' -Severity Critical -Account $Snapshot.Name -Message "OneDrive reports a sync stall (syncStallDetected=$($counters.SyncStall))."
    }
    if ($counters.ScanStall -gt 0) {
        $Issues.Value += New-MonitorIssue -Code 'Sync.ScanStall' -Severity Critical -Account $Snapshot.Name -Message "OneDrive reports a scan stall (scanStateStallDetected=$($counters.ScanStall))."
    }

    $failureFields = @(
        @{ Name = 'FailedUploads'; Label = 'failed upload(s)' },
        @{ Name = 'FailedDownloads'; Label = 'failed download(s)' },
        @{ Name = 'Warnings'; Label = 'file warning(s)' },
        @{ Name = 'UploadErrors'; Label = 'upload error event(s)' },
        @{ Name = 'RealizerErrors'; Label = 'file realization error(s)' }
    )
    # The counters are totals since OneDrive started: only growth since the last cycle is news, and the
    # issue clears when it stops. A torn read counts as zero, so both reads must be whole.
    if ($null -eq $previousCounters -or $PreviousSnapshot.DiagnosticsReadable -ne $true -or -not $Snapshot.DiagnosticsReadable) { return }
    foreach ($field in $failureFields) {
        $value = [long]$counters.($field.Name)
        $growth = $value - (Get-ObjectLongValue -Object $previousCounters -Name $field.Name)
        if ($growth -le 0) { continue }
        $Issues.Value += New-MonitorIssue -Code ("Sync.{0}" -f $field.Name) -Severity Warning -Account $Snapshot.Name -Message "OneDrive reports $growth new $($field.Label) ($value in total)."
    }
}

function Get-HealthStatus {
    param([array]$Issues)
    if (@($Issues | Where-Object { $_.Severity -eq 'Critical' }).Count -gt 0) { return 'Critical' }
    if (@($Issues | Where-Object { $_.Severity -eq 'Warning' }).Count -gt 0) { return 'Warning' }
    return 'Healthy'
}

function Get-IssueFingerprint {
    param([array]$Issues)
    if (@($Issues).Count -eq 0) { return 'Healthy' }
    return (@($Issues | Sort-Object Code, Account | ForEach-Object {
        '{0}|{1}|{2}' -f $_.Code, $_.Severity, $_.Account
    }) -join ' || ')
}

function Read-MonitorState {
    if ($null -ne $script:UnsavedState) { return $script:UnsavedState }
    return Read-MonitorJsonOrNull -Path $StatePath
}

function Write-MonitorState {
    param([Parameter(Mandatory = $true)]$State)
    try {
        Save-MonitorJson -Path $StatePath -Value $State
        $script:UnsavedState = $null
    }
    catch {
        Write-MonitorLog "WARN state file could not be saved: $($_.Exception.Message)"
        # Kept in memory, in the shape a read of the file gives, so the next cycle still knows what was sent.
        $script:UnsavedState = $State | ConvertTo-Json -Depth 10 | ConvertFrom-Json
    }
}

function Get-AlertAccountLabel {
    param($Issue)
    $name = [string]$Issue.Account
    if ([string]$Issue.Code -like 'Library.*') { return "Library: $name" }
    if ([string]::IsNullOrWhiteSpace($name)) { return 'OneDrive app' }
    # Registry names such as Business1 mean nothing to IT; show the signed-in email instead.
    try {
        $email = [string](Get-ItemProperty -LiteralPath ("HKCU:\Software\Microsoft\OneDrive\Accounts\" + $name) -Name UserEmail -ErrorAction Stop).UserEmail
        if ($email) { return "OneDrive: $email" }
    } catch { }
    return "OneDrive: $name"
}

function Get-AlertIssueText {
    param($Issue)
    $message = ([string]$Issue.Message).Trim()
    if ([string]$Issue.Code -like 'Library.*') {
        switch -Wildcard ([string]$Issue.Code) {
            'Library.NeedsReview' { return 'Files need a decision (keep local, keep cloud or keep both) in the dashboard.' }
            'Library.Blocked' { return 'Sync is blocked; open the dashboard for the error.' }
            'Library.ReadVerified_WriteNotVerified' { return 'Write access has not been verified yet.' }
            'Library.MappingMissing' { return 'The local library mapping is no longer reported by OneDrive.' }
            'Library.BaselineRequired' { return 'A verified sync baseline is required.' }
            'Library.StuckFile' { return $message }
        }
    }
    return $message
}

function New-AlertCard {
    param([Parameter(Mandatory = $true)]$Result, [string]$Reason)
    $emoji = @{ Critical = 0x1F534; Warning = 0x1F7E0; Healthy = 0x1F7E2; Test = 0x1F9EA; Completed = 0x1F7E2; Incomplete = 0x1F7E0; Failed = 0x1F534 }
    $style = @{ Critical = 'attention'; Warning = 'warning'; Healthy = 'good'; Test = 'emphasis'; Completed = 'good'; Incomplete = 'warning'; Failed = 'attention' }
    $status = [string]$Result.Status
    $icon = if ($emoji.ContainsKey($status)) { [char]::ConvertFromUtf32($emoji[$status]) + ' ' } else { '' }
    $headline = if ($Result.PSObject.Properties['Subject']) { [string]$Result.Subject } else { switch ($status) {
        'Critical' { 'OneDrive sync needs attention now' }
        'Warning'  { 'OneDrive sync warning' }
        'Healthy'  { 'OneDrive sync has recovered' }
        'Test'     { 'Test alert - no action needed' }
        default    { "OneDrive sync: $status" }
    } }
    $reasonText = switch ($Reason) {
        'forced-sync'   { 'Daily forced sync report' }
        'initial'       { 'First check after start' }
        'state-changed' { 'New or changed problem' }
        'reminder'      { 'Reminder - still unresolved' }
        'recovered'     { 'All problems cleared' }
        'latest-state'  { 'Latest state (earlier alerts were queued)' }
        'test'          { 'Manual test from the dashboard' }
        default         { $Reason }
    }
    $issues = @($Result.Issues)
    $critical = @($issues | Where-Object { $_.Severity -eq 'Critical' })
    $warning = @($issues | Where-Object { $_.Severity -eq 'Warning' })

    $body = New-Object System.Collections.ArrayList
    [void]$body.Add([ordered]@{
        type = 'Container'; style = $(if ($style.ContainsKey($status)) { $style[$status] } else { 'emphasis' }); bleed = $true
        items = @(
            [ordered]@{ type = 'TextBlock'; text = $icon + $headline; size = 'Large'; weight = 'Bolder'; wrap = $true },
            [ordered]@{ type = 'TextBlock'; text = ([string]$Result.Computer + '  |  ' + [string]$Result.TimestampLocal); isSubtle = $true; spacing = 'None'; wrap = $true }
        )
    })
    $facts = @(
        [ordered]@{ title = 'Computer'; value = [string]$Result.Computer },
        [ordered]@{ title = 'Windows user'; value = "$env:USERDOMAIN\$env:USERNAME" },
        [ordered]@{ title = 'Why sent'; value = $reasonText }
    )
    if ($issues.Count) { $facts += [ordered]@{ title = 'Problems'; value = ('{0} critical, {1} warning(s)' -f $critical.Count, $warning.Count) } }
    [void]$body.Add([ordered]@{ type = 'FactSet'; facts = $facts; spacing = 'Medium' })
    if ($Result.PSObject.Properties['Lines']) {
        foreach ($line in @($Result.Lines)) { [void]$body.Add([ordered]@{ type = 'TextBlock'; text = [string]$line; wrap = $true; spacing = 'Small' }) }
    }

    $shown = 0; $limit = 12
    foreach ($group in @(@{ Name = 'Critical'; Items = $critical; Color = 'Attention' }, @{ Name = 'Warning'; Items = $warning; Color = 'Warning' })) {
        if (-not $group.Items.Count) { continue }
        [void]$body.Add([ordered]@{ type = 'TextBlock'; text = ('{0} ({1})' -f $group.Name.ToUpperInvariant(), $group.Items.Count); weight = 'Bolder'; color = $group.Color; separator = $true; spacing = 'Medium' })
        # Name each account or library once, then list its problems underneath. Plain text
        # (no markdown) so the card reads the same in Teams, Outlook and email clients.
        foreach ($accountGroup in @($group.Items | Group-Object { Get-AlertAccountLabel $_ })) {
            if ($shown -ge $limit) { break }
            [void]$body.Add([ordered]@{ type = 'TextBlock'; text = $accountGroup.Name; weight = 'Bolder'; size = 'Small'; spacing = 'Small'; wrap = $true })
            foreach ($issue in $accountGroup.Group) {
                if ($shown -ge $limit) { break }
                [void]$body.Add([ordered]@{ type = 'TextBlock'; text = ([string][char]0x2022 + ' ' + (Get-AlertIssueText $issue)); wrap = $true; spacing = 'None' })
                $shown++
            }
        }
    }
    if ($issues.Count -gt $shown) { [void]$body.Add([ordered]@{ type = 'TextBlock'; text = ('...and {0} more. See monitor.log on the computer.' -f ($issues.Count - $shown)); isSubtle = $true; wrap = $true }) }
    if ($status -eq 'Healthy') { [void]$body.Add([ordered]@{ type = 'TextBlock'; text = 'All OneDrive problems reported earlier have cleared. No action needed.'; wrap = $true; spacing = 'Medium' }) }
    $footer = if ($status -eq 'Test') { 'If you can read this, alert delivery works.' } else { 'Open OneDrive Sync Monitor on this computer (desktop shortcut) for details and actions.' }
    [void]$body.Add([ordered]@{ type = 'TextBlock'; text = $footer + "  OneDrive Sync Monitor v$script:MonitorVersion"; isSubtle = $true; size = 'Small'; wrap = $true; separator = $true; spacing = 'Medium' })

    return [ordered]@{
        '$schema' = 'http://adaptivecards.io/schemas/adaptive-card.json'
        type      = 'AdaptiveCard'
        version   = '1.4'
        msteams   = @{ width = 'Full' }
        body      = @($body)
    }
}

function Send-WebhookAlert {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Url,
        [Parameter(Mandatory = $true)]$Result,
        [Parameter(Mandatory = $true)][string]$Reason,
        [bool]$SendItEmail = $true
    )
    if ([string]::IsNullOrWhiteSpace($Url)) { return $false }

    $payload = [ordered]@{
        type         = 'message'
        attachments  = @(
            [ordered]@{
                contentType = 'application/vnd.microsoft.card.adaptive'
                contentUrl  = $null
                content     = (New-AlertCard -Result $Result -Reason $Reason)
            }
        )
        monitor      = $script:MonitorName
        status       = $Result.Status
        subject      = $(if ($Result.PSObject.Properties['Subject']) { [string]$Result.Subject } else { '' })
        reason       = $Reason
        timestampUtc = $Result.TimestampUtc
        timestampLocal = $Result.TimestampLocal
        computer     = $Result.Computer
        recipient    = 'it@aspectengineering.com.au'
        sendEmail    = $SendItEmail
        text         = $Result.Text
        user         = "$env:USERDOMAIN\$env:USERNAME"
        issues       = @($Result.Issues | ForEach-Object {
            [ordered]@{ code = $_.Code; severity = $_.Severity; account = $_.Account; message = $_.Message }
        })
        accounts     = @($Result.Accounts | ForEach-Object {
            [ordered]@{
                name              = $_.Name
                root              = $_.Root
                rootExists        = $_.RootExists
                diagnosticsAgeMin = $_.DiagnosticsAgeMinutes
                progress          = $_.Progress
                errorCounters     = $_.ErrorCounters
            }
        })
    }

    $script:WebhookTimedOut = $false
    try {
        $json = $payload | ConvertTo-Json -Depth 10
        # Send bytes: PS 5.1 encodes a string body as ISO-8859-1, losing non-ASCII text.
        Invoke-RestMethod -Uri $Url -Method Post -ContentType 'application/json; charset=utf-8' -Body ([Text.Encoding]::UTF8.GetBytes($json)) -TimeoutSec 15 | Out-Null
        Write-MonitorLog "INFO webhook sent: status=$($Result.Status), reason=$Reason"
        return $true
    }
    catch {
        # A timeout may still have been delivered (a slow flow answers late).
        $script:WebhookTimedOut = $_.Exception -is [Net.WebException] -and $_.Exception.Status -eq [Net.WebExceptionStatus]::Timeout
        Write-MonitorLog "ERROR webhook failed: $($_.Exception.Message)"
        return $false
    }
}

function Test-MultiLibraryConfigured {
    # From the install state, not the Run entry: a removed Run entry must not hide a dead supervisor.
    param([string]$LibrariesRoot = $script:LibrariesRoot)
    return (Test-Path -LiteralPath $LibrariesRoot -PathType Container)
}

function Get-SupervisorPause {
    # supervisor.stop says who paused sync: "interactive <pid> <utc>" (a helper doing one action) or
    # "operator <utc>". Any other content, or none, is an operator pause dated by the file.
    param([string]$LibrariesRoot = $script:LibrariesRoot)
    $path = Join-Path $LibrariesRoot 'supervisor.stop'
    $file = Get-Item -LiteralPath $path -ErrorAction SilentlyContinue
    if (-not $file) { return $null }
    $text = ''
    try { $text = [IO.File]::ReadAllText($path).Trim() } catch { }
    $pause = [pscustomobject]@{ Kind = 'operator'; ProcessId = 0; SinceUtc = $file.LastWriteTimeUtc }
    if ($text -match '^interactive\s+(\d+)\s+(\S+)$') { $pause.Kind = 'interactive'; $pause.ProcessId = [int]$Matches[1]; $since = $Matches[2] }
    elseif ($text -match '^operator\s+(\S+)$') { $since = $Matches[1] }
    else { $since = $null }
    $parsed = ConvertTo-MonitorUtcDateTime $since
    if ($null -ne $parsed) { $pause.SinceUtc = $parsed }
    return $pause
}

function Test-SupervisorAlive {
    # Alive when its cycle status or its forced-sync heartbeat is under 15 minutes old. A separate
    # thread writes the heartbeat, so it proves nothing once the run is 15 minutes past its deadline.
    param($CheckedUtc, $HeartbeatUtc, $DeadlineUtc, [DateTime]$NowUtc)
    $deadline = ConvertTo-MonitorUtcDateTime $DeadlineUtc
    if ($null -ne $deadline -and ($NowUtc - $deadline).TotalMinutes -gt 15) { $HeartbeatUtc = $null }
    foreach ($value in @($CheckedUtc, $HeartbeatUtc)) {
        $time = ConvertTo-MonitorUtcDateTime $value
        if ($null -ne $time -and ($NowUtc - $time).TotalMinutes -lt 15) { return $true }
    }
    return $false
}

function Get-RecentSupervisorRestarts {
    # Restarts the monitor made in the last hour, from supervisor-recovery.json.
    param($Record, [DateTime]$NowUtc)
    return @(@($Record.Restarts) | ForEach-Object { ConvertTo-MonitorUtcDateTime $_ } |
        Where-Object { $null -ne $_ -and ($NowUtc - $_).TotalMinutes -lt 60 })
}

function Get-SupervisorCrashLoop {
    # A crash loop starts at 3 restarts in an hour and lasts (CrashLoop in supervisor-recovery.json) until
    # the supervisor has been up 30 minutes after its last restart: its status or forced-sync heartbeat
    # was written more than 30 minutes after it. That also ends the count of restarts.
    param([string]$LibrariesRoot = $script:LibrariesRoot, $Record, [DateTime]$NowUtc)
    $times = @(@($Record.Restarts) | ForEach-Object { ConvertTo-MonitorUtcDateTime $_ } | Where-Object { $null -ne $_ } | Sort-Object -Descending)
    if ($times.Count -gt 0) {
        $status = Read-MonitorJsonOrNull -Path (Join-Path $LibrariesRoot 'status.json')
        $forced = Read-ForcedSyncRecord -LibrariesRoot $LibrariesRoot
        foreach ($value in @($status.CheckedUtc, $forced.HeartbeatUtc)) {
            $alive = ConvertTo-MonitorUtcDateTime $value
            if ($null -ne $alive -and $alive -gt $times[0].AddMinutes(30)) { return [pscustomobject]@{ Active = $false; Restarts = @() } }
        }
    }
    $restarts = @(Get-RecentSupervisorRestarts -Record $Record -NowUtc $NowUtc)
    return [pscustomobject]@{ Active = ($Record.CrashLoop -eq $true -or $restarts.Count -ge 3); Restarts = $restarts }
}

function Get-SupervisorCrashLoopIssue {
    # Each restarted supervisor publishes a fresh status, so only the restart history shows a crash loop.
    param([string]$LibrariesRoot = $script:LibrariesRoot, [DateTime]$NowUtc)
    $loop = Get-SupervisorCrashLoop -LibrariesRoot $LibrariesRoot -Record (Read-MonitorJsonOrNull -Path (Join-Path $LibrariesRoot 'supervisor-recovery.json')) -NowUtc $NowUtc
    if (-not $loop.Active) { return $null }
    $restarts = @($loop.Restarts)
    $lastError = 'supervisor-error.log has no entry.'
    try {
        # Entries start with their UTC time ({0:u}) and are separated by a blank line.
        $lines = @(Get-Content -LiteralPath (Join-Path $LibrariesRoot 'supervisor-error.log') -Tail 200 -Encoding UTF8 -ErrorAction Stop)
        $entry = @($lines | Where-Object { $_ -match '^\d{4}-\d\d-\d\d \d\d:\d\d:\d\dZ ' }) | Select-Object -Last 1
        if ($entry) { $lastError = [string]$entry }
    } catch { }
    return New-MonitorIssue -Code 'Library.SupervisorCrashLoop' -Severity Critical -Message ("The sync supervisor was restarted {0} times in the last hour. Last error: {1}" -f $restarts.Count, $lastError)
}

function Get-LibraryHealthWatch {
    # Retrying, or Pending with no new transfer, is normal work for a while; an hour of it is a problem.
    # Returns the per-library "unhealthy since" record kept in state.json, and the issues it raises.
    param([array]$Libraries, $Prior, [DateTime]$NowUtc)
    $watch = [ordered]@{}
    $issues = @()
    foreach ($library in @($Libraries | Where-Object { $_ -and [string]$_.Status -in @('Retrying', 'Pending') })) {
        $status = [string]$library.Status
        $key = if ($library.Id) { [string]$library.Id } else { [string]$library.Name }
        $transfer = [string]$library.LastTransferUtc
        $previous = if ($Prior -and $Prior.PSObject.Properties[$key]) { $Prior.PSObject.Properties[$key].Value } else { $null }
        $since = $NowUtc
        if ($previous -and [string]$previous.Status -eq $status -and ($status -eq 'Retrying' -or [string]$previous.LastTransferUtc -eq $transfer)) {
            $priorSince = ConvertTo-MonitorUtcDateTime $previous.SinceUtc
            if ($null -ne $priorSince) { $since = $priorSince }
        }
        $watch[$key] = [ordered]@{ Status = $status; SinceUtc = $since.ToString('o'); LastTransferUtc = $transfer }
        $minutes = [int][Math]::Floor(($NowUtc - $since).TotalMinutes)
        if ($minutes -ge 60) {
            $message = if ($status -eq 'Retrying') { "Sync has been retrying failed transfers for $minutes minutes." } else { "Files have been pending for $minutes minutes with no transfer." }
            $issues += New-MonitorIssue -Code ('Library.' + $status) -Severity Warning -Account ([string]$library.Name) -Message $message
        }
    }
    return [pscustomobject]@{ Watch = $watch; Issues = $issues }
}

function Test-ForcedSyncWindow {
    # OneDrive must be running from 10 minutes before the forced-sync time until that day's run has
    # finished or can no longer start (the catch-up window closed), and during any run. Never while
    # sync is paused: no run starts then.
    param([Parameter(Mandatory = $true)]$Config, [DateTime]$NowUtc, [string]$LibrariesRoot = $script:LibrariesRoot)
    if (-not (Test-MultiLibraryConfigured -LibrariesRoot $LibrariesRoot)) { return $false }
    if (Get-SupervisorPause -LibrariesRoot $LibrariesRoot) { return $false }
    $record = Read-ForcedSyncRecord -LibrariesRoot $LibrariesRoot
    if ([string]$record.Status -eq 'Running') {
        # A Running record past its deadline is a run that died, not one that needs OneDrive.
        $deadline = ConvertTo-MonitorUtcDateTime $record.DeadlineUtc
        return ($null -eq $deadline -or ($NowUtc - $deadline).TotalMinutes -le 15)
    }
    if (-not $Config.ForcedSyncEnabled) { return $false }
    $due = (Get-DailySlot -NowUtc $NowUtc -Time ([string]$Config.ForcedSyncTime) -TimeZoneId ([string]$Config.ForcedSyncTimeZone)).Utc
    $opens = $due.AddMinutes(-10)
    if ($NowUtc -lt $opens -or $NowUtc -ge $due.AddHours([double]$Config.ForcedSyncCatchUpHours)) { return $false }
    $started = ConvertTo-MonitorUtcDateTime $record.StartedUtc
    return -not ($null -ne $started -and $started -ge $opens)
}

function Invoke-ForcedSyncReport {
    # One report per forced-sync run (a continuation '<RunId>-2' is a run of its own), or per day
    # when sync was paused at the forced-sync time, sent straight to the webhook.
    # forced-sync-reported.json is written only after the send worked, so a failed send is retried
    # next cycle. A run reported Failed because its heartbeat went stale (ReportedStatus 'Stale') gets
    # one follow-up when the supervisor records its real result.
    param([Parameter(Mandatory = $true)]$Config, [DateTime]$NowUtc = [DateTime]::UtcNow, [string]$LibrariesRoot = $script:LibrariesRoot)
    if (-not (Test-MultiLibraryConfigured -LibrariesRoot $LibrariesRoot)) { return }
    $reportedPath = Join-Path $LibrariesRoot 'forced-sync-reported.json'
    $reported = Read-MonitorJsonOrNull -Path $reportedPath
    $record = Read-ForcedSyncRecord -LibrariesRoot $LibrariesRoot
    $report = $null
    $runId = [string]$record.RunId
    $final = [string]$record.Status -in @('Completed', 'Incomplete', 'Failed')
    $started = ConvertTo-MonitorUtcDateTime $record.StartedUtc
    if (-not $runId) { }
    elseif ($runId -eq [string]$reported.RunId) {
        if ($final -and [string]$reported.ReportedStatus -eq 'Stale') {
            $report = @{ RunId = $runId; Status = [string]$record.Status; Libraries = @($record.Libraries)
                Summary = [string]$record.Summary + ' (Final result; the earlier Failed report said the supervisor had stopped.)' }
        }
    }
    # The paused-day report already said no run happened; the 'missed' record of that day adds nothing.
    elseif ($runId -eq [string]$reported.PausedRunId -and [string]$record.Status -eq 'Failed' -and $null -eq $started) { }
    elseif ($final) {
        $report = @{ RunId = $runId; Status = [string]$record.Status; Summary = [string]$record.Summary; Libraries = @($record.Libraries) }
    }
    elseif ([string]$record.Status -eq 'Running') {
        $heartbeat = ConvertTo-MonitorUtcDateTime $record.HeartbeatUtc
        $deadline = ConvertTo-MonitorUtcDateTime $record.DeadlineUtc
        if (($null -ne $heartbeat -and ($NowUtc - $heartbeat).TotalMinutes -gt 15) -or ($null -ne $deadline -and ($NowUtc - $deadline).TotalMinutes -gt 15)) {
            $report = @{ RunId = $runId; Status = 'Failed'; Libraries = @($record.Libraries); Stale = $true
                Summary = "The supervisor stopped during the run (last stage: $($record.Stage))." }
        }
    }
    if (-not $report -and $Config.ForcedSyncEnabled) {
        $slot = Get-DailySlot -NowUtc $NowUtc -Time ([string]$Config.ForcedSyncTime) -TimeZoneId ([string]$Config.ForcedSyncTimeZone)
        $pause = Get-SupervisorPause -LibrariesRoot $LibrariesRoot
        # An operator pause at the forced-sync time means no run that day. The supervisor waits for an
        # interactive pause to lift, so that one counts only if it lasts until the catch-up window closes.
        $reportFrom = if ($pause.Kind -eq 'interactive') { $slot.Utc.AddHours([double]$Config.ForcedSyncCatchUpHours) } else { $slot.Utc }
        if ($pause -and $NowUtc -ge $reportFrom -and [string]$reported.PausedRunId -ne $slot.Id -and
            -not ($null -ne $started -and $started -ge $slot.Utc)) {
            $report = @{ RunId = $slot.Id; Status = 'Failed'; Summary = 'No forced sync ran: sync is paused.'; Libraries = @(); Paused = $true }
        }
    }
    if (-not $report) { return }

    $computer = if (-not [string]::IsNullOrWhiteSpace([string]$Config.ComputerName)) { [string]$Config.ComputerName } else { $env:COMPUTERNAME }
    $subject = 'Forced sync {0}: {1} (run {2})' -f $report.Status, $computer, $report.RunId
    $lines = @(foreach ($library in @($report.Libraries | Where-Object { $_ })) {
        $numbers = @(foreach ($field in @('CloudChanges', 'LocalSwept', 'Pulled', 'Pushed', 'Verified', 'WaitingForOneDrive', 'CloudNotApplied', 'Stuck', 'Review', 'Pending', 'Failed', 'StaleAwaiting', 'Error')) {
            $value = if ($field -eq 'Error') { [string]$library.Error } else { Get-ObjectLongValue -Object $library -Name $field }
            if ($field -notin @('StaleAwaiting', 'Error') -or $value) { '{0} {1}' -f $field, $value }
        })
        # The cloud changes OneDrive has not applied are what IT must check by hand: name them (first 20).
        $notApplied = @(@($library.NotAppliedPaths) | Where-Object { $_ } | Select-Object -First 20)
        if ($notApplied.Count) { $numbers += 'not applied: ' + ($notApplied -join '; ') }
        '{0} ({1}): {2}' -f $library.Name, $library.Status, ($numbers -join ', ')
    })
    $lines += 'Summary: ' + $report.Summary
    $text = $subject + ' | ' + ($lines -join ' | ')
    if ([string]::IsNullOrWhiteSpace([string]$Config.WebhookUrl)) {
        # Without a readable config.json the webhook is unknown, not absent: the report waits.
        if ($script:ConfigReadError) { Write-MonitorLog "WARN forced sync report for run $($report.RunId) waits until config.json can be read."; return }
        if ($script:WebhookUnreadable) { Write-MonitorLog "WARN forced sync report for run $($report.RunId) waits until the webhook can be read."; return }
        Write-MonitorLog "INFO forced sync report (no webhook configured): $text"
    }
    else {
        $result = [pscustomobject]@{
            Status = $report.Status; Subject = $subject; Lines = $lines; Text = $text; Computer = $computer
            TimestampUtc = $NowUtc.ToString('o'); TimestampLocal = [DateTimeOffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz'); Issues = @(); Accounts = @()
        }
        if ($null -ne $script:ForcedReportNotBeforeUtc -and $NowUtc -lt $script:ForcedReportNotBeforeUtc) { return }
        if (-not (Send-WebhookAlert -Url ([string]$Config.WebhookUrl) -Result $result -Reason 'forced-sync' -SendItEmail ([bool]$Config.NotifyItEmailEnabled))) {
            # A send that timed out may have arrived: wait 5 minutes before sending it again.
            $script:ForcedReportNotBeforeUtc = if ($script:WebhookTimedOut) { $NowUtc.AddMinutes(5) } else { $null }
            return
        }
    }
    $saved = [ordered]@{ RunId = [string]$reported.RunId; ReportedStatus = [string]$reported.ReportedStatus; PausedRunId = [string]$reported.PausedRunId }
    if ($report.Paused) { $saved.PausedRunId = $report.RunId }
    else { $saved.RunId = $report.RunId; $saved.ReportedStatus = if ($report.Stale) { 'Stale' } else { $report.Status } }
    Save-MonitorJson -Path $reportedPath -Value $saved
}

function Invoke-PausedSyncRecovery {
    # Resumes sync paused by a helper or dashboard process that has gone. Never resumes an operator pause.
    param([string]$InstallPath = $PSScriptRoot, [string]$LibrariesRoot = $script:LibrariesRoot)
    $pause = Get-SupervisorPause -LibrariesRoot $LibrariesRoot
    if (-not $pause -or $pause.Kind -ne 'interactive') { return }
    # CIM gives the start time of any process; Get-Process cannot read it for another user's process
    # (a service that took the id after a reboot). If CIM fails the pause stays, and the check warns
    # about it after 60 minutes.
    try { $owner = Get-CimInstance -ClassName Win32_Process -Filter ('ProcessId = {0}' -f $pause.ProcessId) -ErrorAction Stop }
    catch { Write-MonitorLog "WARN the process that paused sync cannot be looked up: $($_.Exception.Message)"; return }
    # A process started after the pause only reuses the id.
    if ($owner -and $null -ne $owner.CreationDate -and $owner.CreationDate.ToUniversalTime() -le $pause.SinceUtc) { return }
    $scriptPath = Join-Path $InstallPath 'MultiLibrarySync.ps1'
    if (-not (Test-Path -LiteralPath $scriptPath -PathType Leaf)) { return }
    Write-MonitorLog "RECOVERY sync was paused by process $($pause.ProcessId), which has exited; resuming sync."
    $exe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process -FilePath $exe -ArgumentList ('-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $scriptPath + '" -Enable -DataRoot "' + $LibrariesRoot + '"') -WindowStyle Hidden -ErrorAction Stop | Out-Null
}

function Invoke-OneDriveCheck {
    param([DateTime]$NowUtc = [DateTime]::UtcNow)
    $config = Get-MonitorConfig
    $state = Read-MonitorState
    $issues = @()
    if (-not $script:ConfigReadError) { $script:ConfigUnreadableSinceUtc = $null }
    elseif ($null -eq $script:ConfigUnreadableSinceUtc) { $script:ConfigUnreadableSinceUtc = $NowUtc }
    if ($script:ConfigReadError -and ($NowUtc - $script:ConfigUnreadableSinceUtc).TotalMinutes -ge 5) {
        $issues += New-MonitorIssue -Code 'Alert.ConfigUnreadable' -Severity Critical -Message "config.json cannot be read; the monitor keeps its last good settings: $script:ConfigReadError"
    }
    $processes = @(Get-SessionOneDriveProcess)
    # Remember which OneDrive.exe this user runs, so a later start uses the same copy.
    $oneDriveExePath = @($processes | ForEach-Object { $_.Path } | Where-Object { $_ })[0]
    if (-not $oneDriveExePath -and $state) { $oneDriveExePath = $state.OneDriveExePath }
    $accounts = @(Get-OneDriveAccounts)
    $accountSnapshots = @()

    if ($processes.Count -eq 0) {
        $issues += New-MonitorIssue -Code 'Process.Stopped' -Severity Critical -Message 'OneDrive.exe is not running.'
    }
    elseif (@($processes | Where-Object { $_.Responding -eq $false }).Count -gt 0) {
        $issues += New-MonitorIssue -Code 'Process.NotResponding' -Severity Critical -Message 'OneDrive.exe is running but not responding.'
    }
    if ($accounts.Count -eq 0) {
        $issues += New-MonitorIssue -Code 'Account.NotConfigured' -Severity Critical -Message 'No OneDrive account with a configured local sync folder was found.'
    }

    foreach ($account in $accounts) {
        $snapshot = Get-AccountSnapshot -Account $account
        $previousSnapshot = Get-PreviousAccount -State $state -Name $snapshot.Name
        Add-AccountIssues -Snapshot $snapshot -PreviousSnapshot $previousSnapshot -StaleMinutes $config.DiagnosticsStaleMinutes -StallMinutes $config.StallMinutes -Issues ([ref]$issues)
        $accountSnapshots += $snapshot
    }

    $cloudRunKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    $cloudRun = Get-ItemProperty -Path $cloudRunKey -Name 'OneDriveCloudBackup' -ErrorAction SilentlyContinue
    if ($null -ne $cloudRun -and $cloudRun.OneDriveCloudBackup) {
        try {
            if (-not (Test-Path -LiteralPath $CloudStatePath)) { throw 'Cloud backup state is missing.' }
            $cloudState = Read-MonitorJsonFile -Path $CloudStatePath
            if ($cloudState.LastFailure) { throw ('Cloud backup failed: ' + [string]$cloudState.LastFailure) }
            $lastSuccess = ConvertTo-MonitorUtcDateTime $cloudState.LastSuccessfulCycleUtc
            if ($null -eq $lastSuccess -or ([DateTime]::UtcNow - $lastSuccess).TotalMinutes -gt 15) {
                throw 'Cloud backup has no recent successful cycle.'
            }
            $lastCycle = ConvertTo-MonitorUtcDateTime $cloudState.LastCycleUtc
            if ($null -eq $lastCycle -or ([DateTime]::UtcNow - $lastCycle).TotalMinutes -gt 15) {
                throw 'Cloud backup has not completed a monitor cycle in 15 minutes.'
            }
        }
        catch {
            $issues += New-MonitorIssue -Code 'CloudBackup.Stalled' -Severity Warning -Message $_.Exception.Message
        }
    }

    $libraryWatch = [ordered]@{}
    $multiConfigured = Test-MultiLibraryConfigured
    if ($multiConfigured) {
        try {
            $multiStatus = $null
            $unavailable = 'Multi-library supervisor has no recent completed cycle.'
            try { $multiStatus = Read-MonitorJsonFile -Path (Join-Path $script:LibrariesRoot 'status.json') }
            catch { $unavailable = $_.Exception.Message }
            $forcedRecord = Read-ForcedSyncRecord
            $pause = Get-SupervisorPause
            if ($pause) {
                # A paused supervisor publishes nothing; a pause that lasts is a problem, also one for a
                # single action that never lifted (its owner hung, or the resume failed).
                $pausedMinutes = [int][Math]::Floor(($NowUtc - $pause.SinceUtc).TotalMinutes)
                if ($pausedMinutes -gt 60) {
                    $by = if ($pause.Kind -eq 'interactive') { "process $($pause.ProcessId)" } else { 'the operator' }
                    $issues += New-MonitorIssue -Code 'Library.Paused' -Severity Warning -Message "Sync has been paused by $by for $pausedMinutes minutes."
                }
            }
            elseif (-not (Test-SupervisorAlive -CheckedUtc $multiStatus.CheckedUtc -HeartbeatUtc $forcedRecord.HeartbeatUtc -DeadlineUtc $forcedRecord.DeadlineUtc -NowUtc $NowUtc)) {
                $issues += New-MonitorIssue -Code 'Library.SupervisorUnavailable' -Severity Warning -Message $unavailable
            }
            $libraries = @($multiStatus.Libraries | Where-Object { $_ })
            $watch = Get-LibraryHealthWatch -Libraries $libraries -Prior $state.LibraryWatch -NowUtc $NowUtc
            $libraryWatch = $watch.Watch
            $issues += $watch.Issues
            $crashLoop = Get-SupervisorCrashLoopIssue -NowUtc $NowUtc
            if ($crashLoop) { $issues += $crashLoop }
            foreach ($library in $libraries) {
                if ([string]$library.Status -notin $script:HealthyLibraryStatuses) {
                    $issues += New-MonitorIssue -Code ('Library.'+[string]$library.Status) -Severity Warning -Account ([string]$library.Name) -Message ('Library needs attention: '+[string]$library.Status)
                }
                # Files the OneDrive app has left unsynced for a long time, with the likely cause.
                # One issue per library keeps the alert fingerprint stable while the list changes.
                $stuckFiles = @($library.StuckFiles | Where-Object { $_ -and [int]$_.MinutesUnsynced -ge 30 } | Select-Object -First 3)
                if ($stuckFiles.Count) {
                    $stuckText = @($stuckFiles | ForEach-Object { '{0} ({1}; not synced for {2} min)' -f $_.Path, $_.Reason, $_.MinutesUnsynced }) -join '; '
                    $issues += New-MonitorIssue -Code 'Library.StuckFile' -Severity Warning -Account ([string]$library.Name) -Message ('OneDrive is not syncing: ' + $stuckText)
                }
            }
        } catch { $issues += New-MonitorIssue -Code 'Library.SupervisorUnavailable' -Severity Warning -Message $_.Exception.Message }
    }
    # Tell the sync supervisor to sweep faster while OneDrive is stalled, so the files
    # OneDrive is not syncing are found and handed over (MultiLibrarySync reads this file).
    # Only with multi-library sync: creating the libraries folder would mark it as configured.
    if ($multiConfigured) { try {
        $stallSignal = Join-Path $script:LibrariesRoot 'onedrive-stall.json'
        if (@($issues | Where-Object { $_.Code -in @('Sync.Stall','Sync.NoProgress','Sync.ScanStall') }).Count) {
            @{ DetectedUtc = $NowUtc.ToString('o') } | ConvertTo-Json | Set-Content -LiteralPath $stallSignal -Encoding UTF8
        } elseif (Test-Path -LiteralPath $stallSignal) { Remove-Item -LiteralPath $stallSignal -Force -ErrorAction SilentlyContinue }
    } catch { Write-MonitorLog "WARN stall signal could not be written: $($_.Exception.Message)" } }
    $status = Get-HealthStatus -Issues $issues
    $fingerprint = Get-IssueFingerprint -Issues $issues
    $timestampUtc = [DateTime]::UtcNow.ToString('o')
    $timestampLocal = [DateTimeOffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz')
    $computer = if (-not [string]::IsNullOrWhiteSpace([string]$config.ComputerName)) { [string]$config.ComputerName } else { $env:COMPUTERNAME }
    $issueText = if ($issues.Count -eq 0) { 'OneDrive sync has recovered.' } else { @($issues | ForEach-Object { "[$($_.Severity)] $($_.Account): $($_.Message)" }) -join '; ' }
    $result = [pscustomobject]@{
        Status       = $status
        Fingerprint  = $fingerprint
        TimestampUtc = $timestampUtc
        TimestampLocal = $timestampLocal
        Issues       = @($issues)
        Accounts     = @($accountSnapshots)
        ProcessCount = $processes.Count
        Computer     = $computer
        Text         = "OneDrive $status | $computer | $timestampLocal | $issueText"
    }

    $sendAlert = $false
    $reason = 'initial'
    if ($null -eq $state) {
        $sendAlert = $status -ne 'Healthy'
    }
    else {
        if ($state.Fingerprint -ne $fingerprint -or $state.Status -ne $status) {
            $sendAlert = $true
            $reason = if ($status -eq 'Healthy') { 'recovered' } else { 'state-changed' }
        }
        elseif ($status -ne 'Healthy' -and $config.ReminderMinutes -gt 0 -and $state.LastAlertUtc) {
            $lastAlert = ConvertTo-MonitorUtcDateTime $state.LastAlertUtc
            if ($null -ne $lastAlert) {
                if (([DateTime]::UtcNow - $lastAlert).TotalMinutes -ge $config.ReminderMinutes) {
                    $sendAlert = $true
                    $reason = 'reminder'
                }
            }
        }
    }

    $lastAlertUtc = if ($null -ne $state) { $priorAlertTime=ConvertTo-MonitorUtcDateTime $state.LastAlertUtc; if($null -ne $priorAlertTime){$priorAlertTime.ToString('o')}else{$null} } else { $null }
    $lastDeliveredFingerprint = if ($null -ne $state) { [string]$state.LastDeliveredFingerprint } else { $null }
    $lastAttemptUtc = if ($null -ne $state) { $priorAttemptTime=ConvertTo-MonitorUtcDateTime $state.LastAttemptUtc; if($null -ne $priorAttemptTime){$priorAttemptTime.ToString('o')}else{$null} } else { $null }
    $pendingAlerts = @()
    if ($null -ne $state -and $null -ne $state.PendingAlerts) { $pendingAlerts = @($state.PendingAlerts) }
    # Keep only the latest undelivered state; never replay a backlog of stale incidents.
    if ($pendingAlerts.Count -gt 0) { $pendingAlerts = @([pscustomobject]@{ Result = $result; Reason = 'latest-state' }) }

    if ($reason -eq 'reminder' -and @($pendingAlerts | Where-Object { $_.Result.Fingerprint -eq $fingerprint }).Count -gt 0) {
        $sendAlert = $false
    }
    if ($sendAlert) {
        $pendingAlerts = @([pscustomobject]@{ Result = $result; Reason = $reason })
        Write-MonitorLog "ALERT queued: status=$status, reason=$reason"
    }

    $retryDue = $sendAlert
    if (-not $retryDue -and $pendingAlerts.Count -gt 0) {
        $lastAttempt = ConvertTo-MonitorUtcDateTime $lastAttemptUtc
        $retryDue = -not $lastAttemptUtc
        if (-not $retryDue -and $null -ne $lastAttempt) {
            $retryDue = ([DateTime]::UtcNow - $lastAttempt).TotalMinutes -ge 5
        }
    }
    if ($retryDue -and $pendingAlerts.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace([string]$config.WebhookUrl)) {
        $lastAttemptUtc = $timestampUtc
        $remaining = @()
        for ($index = 0; $index -lt $pendingAlerts.Count; $index++) {
            $queued = $pendingAlerts[$index]
            if (Send-WebhookAlert -Url ([string]$config.WebhookUrl) -Result $queued.Result -Reason ([string]$queued.Reason) -SendItEmail ([bool]$config.NotifyItEmailEnabled)) {
                $lastAlertUtc = [DateTime]::UtcNow.ToString('o')
                $lastDeliveredFingerprint = [string]$queued.Result.Fingerprint
            }
            else {
                $remaining = @($pendingAlerts | Select-Object -Skip $index)
                break
            }
        }
        $pendingAlerts = $remaining
    }

    $stateAccounts = [ordered]@{}
    foreach ($snapshot in $accountSnapshots) {
        $stateAccounts[$snapshot.Name] = $snapshot
    }
    Write-MonitorState -State ([ordered]@{
        Version      = 1
        LastCheckUtc = $timestampUtc
        LastAlertUtc = $lastAlertUtc
        LastDeliveredFingerprint = $lastDeliveredFingerprint
        LastAttemptUtc = $lastAttemptUtc
        PendingAlert = ($pendingAlerts.Count -gt 0)
        PendingAlerts = @($pendingAlerts)
        Status       = $status
        Fingerprint  = $fingerprint
        Issues       = @($issues)
        Accounts     = $stateAccounts
        OneDriveExePath = $oneDriveExePath
        LibraryWatch = $libraryWatch
        WebhookUnreadable = [bool]$script:WebhookUnreadable
    })

    $summary = if ($issues.Count -eq 0) { 'no issues' } else { (@($issues | ForEach-Object { "$($_.Severity):$($_.Code)" }) -join ', ') }
    $transition = if ($null -eq $state -or $state.Status -ne $status -or $state.Fingerprint -ne $fingerprint) { 'changed' } else { 'unchanged' }
    Write-MonitorLog "STATUS $status ($transition), process=$($processes.Count), accounts=$($accounts.Count), $summary"
    Write-Host ("{0} [{1}] OneDrive process={2}, accounts={3}; {4}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $status, $processes.Count, $accounts.Count, $summary)
    return $result
}

function Get-SessionOneDriveProcess {
    # Only this user's session: OneDrive of other signed-in users is not ours to watch or stop.
    $sessionId = [Diagnostics.Process]::GetCurrentProcess().SessionId
    @(Get-Process -Name 'OneDrive' -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $sessionId })
}

function Wait-SessionOneDrive {
    param([bool]$Running, [int]$Seconds)
    # Polls every 2 seconds; returns whether this session's OneDrive reached the wanted state in time.
    for ($waited = 0; ; $waited += 2) {
        if ((@(Get-SessionOneDriveProcess).Count -gt 0) -eq $Running) { return $true }
        if ($waited -ge $Seconds) { return $false }
        Start-Sleep -Seconds 2
    }
}

function Start-SessionOneDrive {
    param([string]$Path, [int]$Attempts = 1)
    # A start counts only when OneDrive is still running 10-30 s later: a copy that
    # handed off to an exiting instance has quit by then.
    for ($attempt = 1; $attempt -le $Attempts; $attempt++) {
        Start-Process -FilePath $Path -ArgumentList '/background' -WindowStyle Hidden -ErrorAction Stop | Out-Null
        Start-Sleep -Seconds 10
        if (Wait-SessionOneDrive -Running $true -Seconds 20) { Write-MonitorLog "INFO OneDrive started and running: $Path"; return $true }
        Write-MonitorLog "WARN OneDrive start attempt $attempt is not running after 30 s: $Path"
    }
    return $false
}

function Invoke-SafeOneDriveRecovery {
    # In the forced-sync window OneDrive must run for the forced sync, so it is started even with
    # safe recovery off, and retried after 5 minutes.
    param($Result, $Config, [bool]$ForcedSyncWindow = $false)
    if (-not ($Config.SafeRecoveryEnabled -or $ForcedSyncWindow) -or -not (@($Result.Issues.Code) -contains 'Process.Stopped')) { return }
    # Start only. Never reset, unlink, kill OneDrive or touch synchronized files.
    $recoveryPath = Join-Path (Split-Path -Parent $StatePath) 'recovery-state.json'
    if (Test-Path -LiteralPath $recoveryPath) {
        $lastRecovery = $null
        $cooldownMinutes = 30
        try {
            $prior = Get-Content -LiteralPath $recoveryPath -Raw | ConvertFrom-Json
            $lastRecovery = ConvertTo-MonitorUtcDateTime $prior.LastAttemptUtc
            # A start that did not come up is tried again sooner.
            if ($prior.Verified -eq $false -or $ForcedSyncWindow) { $cooldownMinutes = 5 }
        } catch { Write-MonitorLog "WARN recovery state unreadable: $($_.Exception.Message)" }
        # An unreadable state is treated as no prior attempt; it is rewritten below.
        if ($null -ne $lastRecovery -and ([DateTime]::UtcNow - $lastRecovery).TotalMinutes -lt $cooldownMinutes) { return }
    }
    $candidate = Get-TrustedOneDriveExecutable
    if (-not $candidate) { Write-MonitorLog 'RECOVERY skipped: no trusted Microsoft-signed OneDrive executable found.'; return }
    $started = $false
    $startError = ''
    try { $started = Start-SessionOneDrive -Path $candidate }
    catch { $startError = " ($($_.Exception.Message))" }
    finally {
        Ensure-ParentDirectory $recoveryPath
        @{LastAttemptUtc=[DateTime]::UtcNow.ToString('o');Action='StartOnly';Path=$candidate;Verified=$started} |
            ConvertTo-Json | Set-Content -LiteralPath $recoveryPath -Encoding UTF8
    }
    if ($started) { Write-MonitorLog "RECOVERY started OneDrive and verified it is running: $candidate. Cooldown 30 minutes." }
    else { Write-MonitorLog "ERROR RECOVERY OneDrive is not running after a start of ${candidate}${startError}. Retrying in 5 minutes." }
}

function Get-TrustedOneDriveExecutable {
    # Prefer the copy this user runs, or last ran: with a per-user and a per-machine install
    # both present, starting the other one would bring up a different, possibly stale OneDrive.
    $candidates = @(Get-SessionOneDriveProcess | ForEach-Object { $_.Path })
    $state = Read-MonitorState
    if ($state) { $candidates += $state.OneDriveExePath }
    $candidates += Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDrive.exe'
    foreach ($base in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) { if ($base) { $candidates += Join-Path $base 'Microsoft OneDrive\OneDrive.exe' } }
    foreach ($candidate in $candidates) {
        if ([string]::IsNullOrWhiteSpace([string]$candidate) -or -not (Test-Path -LiteralPath $candidate -PathType Leaf)) { continue }
        $signature = Get-AuthenticodeSignature -LiteralPath $candidate
        if ($signature.Status -eq 'Valid' -and $signature.SignerCertificate.Subject -match 'O=Microsoft Corporation(?:,|$)') { return [string]$candidate }
    }
    return $null
}

function Get-StallRestartDecision {
    param([bool]$Enabled, [bool]$Stalled, $StallSinceUtc, $LastRestartUtc, [int]$Minutes, [DateTime]$NowUtc = [DateTime]::UtcNow, [bool]$ForcedSyncActive = $false)
    if (-not $Enabled) { return 'Disabled' }
    if (-not $Stalled) { return 'NotStalled' }
    # A restart would cut off the forced sync, which needs OneDrive running.
    if ($ForcedSyncActive) { return 'Waiting' }
    if ($null -eq $StallSinceUtc -or ($NowUtc - $StallSinceUtc).TotalMinutes -lt $Minutes) { return 'Waiting' }
    if ($null -ne $LastRestartUtc -and ($NowUtc - $LastRestartUtc).TotalMinutes -lt 120) { return 'Cooldown' }
    return 'Restart'
}

function Invoke-OneDriveStallRecovery {
    param($Result, $Config)
    # Opt-in: restart the OneDrive app when it has reported a stall for StallRestartMinutes.
    # This is what a user would do by hand. It never resets, unlinks or touches files; it can
    # interrupt an upload, which OneDrive resumes after it starts again. At most once per 2 hours.
    $path = Join-Path (Split-Path -Parent $StatePath) 'stall-recovery.json'
    $stalled = @($Result.Issues | Where-Object { $_.Code -in @('Sync.Stall','Sync.NoProgress') }).Count -gt 0
    $record = $null
    if (Test-Path -LiteralPath $path) { try { $record = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json } catch { $record = $null } }
    $since = if ($record) { ConvertTo-MonitorUtcDateTime $record.StallSinceUtc } else { $null }
    $last = if ($record) { ConvertTo-MonitorUtcDateTime $record.LastRestartUtc } else { $null }
    if ($stalled -and $null -eq $since) { $since = [DateTime]::UtcNow }
    if (-not $stalled) { $since = $null }
    $decision = Get-StallRestartDecision -Enabled ([bool]$Config.StallRestartEnabled) -Stalled $stalled -StallSinceUtc $since -LastRestartUtc $last -Minutes ([int]$Config.StallRestartMinutes) `
        -ForcedSyncActive (Test-ForcedSyncActive -Record (Read-ForcedSyncRecord) -NowUtc ([DateTime]::UtcNow))
    $exe = $null
    try {
        if ($decision -eq 'Restart') { $exe = Get-TrustedOneDriveExecutable }
        if ($decision -eq 'Restart' -and -not $exe) { Write-MonitorLog 'RECOVERY stall restart skipped: no trusted Microsoft-signed OneDrive executable found.'; $decision = 'NoExecutable' }
        elseif ($decision -eq 'Restart') {
            Write-MonitorLog ("RECOVERY OneDrive stalled for {0} min; restarting OneDrive: {1}" -f [int]([DateTime]::UtcNow - $since).TotalMinutes, $exe)
            # This stall is handled either way. Only a verified restart starts the 2 hour cooldown;
            # after a failed one, safe recovery starts OneDrive on the next cycle.
            $since = $null
            $decision = 'RestartFailed'
            # A OneDrive.exe started while the old one is still exiting hands off to it and quits,
            # so start only once every OneDrive process of this session has gone.
            $launcher = Start-Process -FilePath $exe -ArgumentList '/shutdown' -WindowStyle Hidden -PassThru -ErrorAction SilentlyContinue
            if ($launcher -and -not $launcher.WaitForExit(30000)) { Write-MonitorLog 'WARN OneDrive /shutdown command still running after 30 s.' }
            if (-not (Wait-SessionOneDrive -Running $false -Seconds 120)) {
                Write-MonitorLog 'WARN OneDrive still running 120 s after /shutdown; stopping it.'
                foreach ($process in @(Get-SessionOneDriveProcess)) { Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue }
                if (-not (Wait-SessionOneDrive -Running $false -Seconds 15)) { throw 'OneDrive is still running after it was stopped.' }
            }
            Write-MonitorLog 'INFO OneDrive has exited; starting it again.'
            if (Start-SessionOneDrive -Path $exe -Attempts 2) { $last = [DateTime]::UtcNow; $decision = 'Restart' }
            else { Write-MonitorLog "ERROR RECOVERY OneDrive restart failed: not running after 2 starts of $exe." }
        }
    }
    catch { Write-MonitorLog "ERROR RECOVERY OneDrive restart failed ($exe): $($_.Exception.Message)" }
    finally {
        try {
            Ensure-ParentDirectory $path
            $sinceText = if ($since) { $since.ToString('o') } else { '' }
            $lastText = if ($last) { $last.ToString('o') } else { '' }
            @{ StallSinceUtc = $sinceText; LastRestartUtc = $lastText; LastDecision = $decision } | ConvertTo-Json | Set-Content -LiteralPath $path -Encoding UTF8
        } catch { Write-MonitorLog "WARN stall recovery state could not be saved: $($_.Exception.Message)" }
    }
}

function Get-MultiLibraryRecoveryDecision {
    param(
        [bool]$SafeRecoveryEnabled,
        [string]$RegisteredCommand,
        [string]$ExpectedCommand,
        [bool]$StopRequested,
        [bool]$SupervisorRunning,
        [string]$LastAttemptUtc,
        [int]$CooldownMinutes = 5,
        [DateTime]$NowUtc = [DateTime]::UtcNow
    )
    if (-not $SafeRecoveryEnabled) { return 'Disabled' }
    if ([string]::IsNullOrWhiteSpace($RegisteredCommand)) { return 'NotEnabled' }
    if (-not [string]::Equals($RegisteredCommand, $ExpectedCommand, [StringComparison]::OrdinalIgnoreCase)) { return 'UnexpectedStartupCommand' }
    if ($StopRequested) { return 'Stopping' }
    if ($SupervisorRunning) { return 'Running' }
    if ($LastAttemptUtc) {
        $last = ConvertTo-MonitorUtcDateTime $LastAttemptUtc
        # An unparseable timestamp is treated as no prior attempt; the next attempt rewrites it.
        if ($null -ne $last -and ($NowUtc - $last).TotalMinutes -lt $CooldownMinutes) { return 'Cooldown' }
    }
    return 'Restart'
}

function Invoke-SafeMultiLibraryRecovery {
    param($Config, [string]$InstallPath = $PSScriptRoot,
        [string]$DataRoot = $script:LibrariesRoot,
        [string]$MutexName = '', [DateTime]$NowUtc = [DateTime]::UtcNow)
    $scriptPath = Join-Path $InstallPath 'MultiLibrarySync.ps1'
    $exe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $scriptPath + '" -DataRoot "' + $DataRoot + '"'
    $expected = '"' + $exe + '" ' + $arguments
    $run = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name OneDriveMultiLibrarySync -ErrorAction SilentlyContinue
    $registered = if ($run) { [string]$run.OneDriveMultiLibrarySync } else { '' }
    $stop = Join-Path $DataRoot 'supervisor.stop'
    $recoveryPath = Join-Path $DataRoot 'supervisor-recovery.json'
    $lastAttempt = ''
    $stored = $null
    if (Test-Path -LiteralPath $recoveryPath -PathType Leaf) {
        try {
            $stored = Get-Content -LiteralPath $recoveryPath -Raw -ErrorAction Stop | ConvertFrom-Json
            $parsedAttempt = ConvertTo-MonitorUtcDateTime $stored.LastAttemptUtc
            $lastAttempt = if($null -eq $parsedAttempt){'invalid'}else{$parsedAttempt.ToString('o')}
        }
        # Empty, zeros (a power cut) or another shape: as if missing, so a dead supervisor is still
        # restarted, and the restart rewrites the file.
        catch { Write-MonitorLog 'WARN multi-library recovery state is unreadable; treated as no earlier restart.'; $stored = $null; $lastAttempt = '' }
    }
    if (-not (Test-Path -LiteralPath $scriptPath -PathType Leaf)) { return }
    # A supervisor that keeps dying is restarted only every 30 minutes, until it stays up 30 minutes.
    $loop = Get-SupervisorCrashLoop -LibrariesRoot $DataRoot -Record $stored -NowUtc $NowUtc
    $restarts = @($loop.Restarts)
    $cooldown = if ($loop.Active) { 30 } else { 5 }
    $precheck = Get-MultiLibraryRecoveryDecision -SafeRecoveryEnabled ([bool]$Config.SafeRecoveryEnabled) `
        -RegisteredCommand $registered -ExpectedCommand $expected -StopRequested (Test-Path -LiteralPath $stop) `
        -SupervisorRunning $false -LastAttemptUtc $lastAttempt -CooldownMinutes $cooldown -NowUtc $NowUtc
    if ($precheck -ne 'Restart') {
        if ($precheck -eq 'UnexpectedStartupCommand') { Write-MonitorLog 'WARN multi-library startup command is unexpected; automatic restart skipped.' }
        return
    }
    if (-not $MutexName) { $MutexName = 'Local\OneDriveMultiLibrarySync-' + [Security.Principal.WindowsIdentity]::GetCurrent().User.Value }
    $mutex = New-Object Threading.Mutex($false, $MutexName)
    try {
        $acquired = $false
        try { $acquired = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $acquired = $true }
        if (-not $acquired) { return }
        # Recheck after taking the supervisor mutex so an intentional pause cannot race a restart.
        $run = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name OneDriveMultiLibrarySync -ErrorAction SilentlyContinue
        $registered = if ($run) { [string]$run.OneDriveMultiLibrarySync } else { '' }
        $decision = Get-MultiLibraryRecoveryDecision -SafeRecoveryEnabled ([bool]$Config.SafeRecoveryEnabled) `
            -RegisteredCommand $registered -ExpectedCommand $expected -StopRequested (Test-Path -LiteralPath $stop) `
            -SupervisorRunning $false -LastAttemptUtc $lastAttempt -CooldownMinutes $cooldown -NowUtc $NowUtc
        if ($decision -ne 'Restart') { return }
        $restarts = @($restarts | ForEach-Object { $_.ToString('o') }) + $NowUtc.ToString('o')
        $crashLoop = $loop.Active -or $restarts.Count -ge 3
        Save-MonitorJson -Path $recoveryPath -Value ([ordered]@{ LastAttemptUtc = $NowUtc.ToString('o'); Action = 'StartMissingSupervisor'; Restarts = $restarts; CrashLoop = $crashLoop })
        Start-Process -FilePath $exe -ArgumentList $arguments -WindowStyle Hidden -ErrorAction Stop | Out-Null
        Write-MonitorLog "RECOVERY started missing multi-library supervisor ($($restarts.Count) restart(s) in the last hour); next restart after $(if ($crashLoop) { 30 } else { 5 }) minutes."
    }
    finally {
        if ($acquired) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}

function Invoke-MonitorLoop {
    # One monitor per user for its whole life: a second copy (tray start racing the logon task)
    # logs one line and returns, so the script exits 0.
    param([string]$MutexName = ('Local\OneDriveSyncMonitor-' + [Security.Principal.WindowsIdentity]::GetCurrent().User.Value))
    $mutex = New-Object Threading.Mutex($false, $MutexName)
    $owned = $false
    try { $owned = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $owned = $true }
    if (-not $owned) {
        $mutex.Dispose()
        Write-MonitorLog "INFO another monitor is already running for this user; this copy (pid $PID) exits."
        return
    }
    try {
        Write-MonitorLog "INFO monitor started (version=$script:MonitorVersion, interval=${IntervalSeconds}s, stale=${DiagnosticsStaleMinutes}m, reminder=${ReminderMinutes}m, once=$Once)"
        while ($true) {
            $nowUtc = [DateTime]::UtcNow
            try {
                $check = Invoke-OneDriveCheck -NowUtc $nowUtc
                $currentConfig = Get-MonitorConfig
                Invoke-SafeOneDriveRecovery -Result $check -Config $currentConfig -ForcedSyncWindow (Test-ForcedSyncWindow -Config $currentConfig -NowUtc $nowUtc)
                Invoke-OneDriveStallRecovery -Result $check -Config $currentConfig
                Invoke-SafeMultiLibraryRecovery -Config $currentConfig -NowUtc $nowUtc
                Invoke-PausedSyncRecovery
                Invoke-ForcedSyncReport -Config $currentConfig -NowUtc $nowUtc
                if (Invoke-UpdatePolicy -Config $currentConfig -NowUtc $nowUtc) { break }
            }
            catch {
                Write-MonitorLog "ERROR monitor cycle failed: $($_.Exception.Message)"
            }
            Start-Sleep -Seconds $IntervalSeconds
        }
    }
    finally {
        $mutex.ReleaseMutex()
        $mutex.Dispose()
    }
}

if ($LoadFunctionsOnly) { return }

if ($TestAlert) {
    $testConfig = Get-MonitorConfig
    if ([string]::IsNullOrWhiteSpace([string]$testConfig.WebhookUrl)) { throw 'A webhook URL is required for -TestAlert.' }
    $testUri = $null
    if (-not [Uri]::TryCreate([string]$testConfig.WebhookUrl, [UriKind]::Absolute, [ref]$testUri) -or
        $testUri.Scheme -ne [Uri]::UriSchemeHttps -or [string]::IsNullOrWhiteSpace($testUri.Host)) {
        throw 'The saved webhook URL is invalid. Re-enter the complete HTTPS URL from the Power Automate flow.'
    }
    $testComputer = if ([string]::IsNullOrWhiteSpace([string]$testConfig.ComputerName)) { $env:COMPUTERNAME } else { [string]$testConfig.ComputerName }
    $testTime = [DateTime]::UtcNow.ToString('o')
    $testLocalTime = [DateTimeOffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz')
    $testResult = [pscustomobject]@{
        Status = 'Test'
        TimestampUtc = $testTime
        TimestampLocal = $testLocalTime
        Computer = $testComputer
        Text = "TEST ONLY | OneDrive monitor | $testComputer | $testLocalTime"
        Issues = @()
        Accounts = @()
    }
    if (-not (Send-WebhookAlert -Url ([string]$testConfig.WebhookUrl) -Result $testResult -Reason 'test' -SendItEmail ([bool]$testConfig.NotifyItEmailEnabled))) { throw 'Test alert could not be delivered. Check monitor.log.' }
    Write-Host "Test alert sent for $testComputer"
    return
}

if ($Once) {
    Write-MonitorLog "INFO monitor started (version=$script:MonitorVersion, interval=${IntervalSeconds}s, stale=${DiagnosticsStaleMinutes}m, reminder=${ReminderMinutes}m, once=$Once)"
    Invoke-OneDriveCheck | Out-Null
    return
}
Invoke-MonitorLoop
