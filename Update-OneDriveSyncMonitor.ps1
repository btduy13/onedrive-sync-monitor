[CmdletBinding(DefaultParameterSetName = 'Url')]
param(
    [Parameter(Mandatory = $true)][string]$Repository,
    [Parameter(Mandatory = $true)][string]$ReleaseTag,
    [Parameter(Mandatory = $true, ParameterSetName = 'Url')][string]$DownloadUrl,
    # A zip the monitor already fetched with gh into a staging folder of this install.
    [Parameter(Mandatory = $true, ParameterSetName = 'Package')][string]$PackagePath,
    [Parameter(Mandatory = $true)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$ExpectedSha256,
    [Parameter(Mandatory = $true)][string]$InstallPath,
    [int]$MonitorPid = 0,
    [string]$PowerShellPath = '',
    [ValidateSet('Standard','MultiLibrary')][string]$PackageVariant = 'Standard',
    # How long the new monitor has to log its start, and the supervisor to finish its batch.
    [int]$VerifySeconds = 180,
    [int]$SupervisorWaitSeconds = 180,
    [switch]$LoadFunctionsOnly
)

$ErrorActionPreference = 'Stop'
$logPath = Join-Path $InstallPath 'monitor.log'
$stagePath = $null
$startedUtc = [DateTime]::UtcNow.ToString('o')
$targetVersion = $ReleaseTag -replace '^v', ''

function Write-UpdaterLog {
    param([Parameter(Mandatory = $true)][string]$Message)
    try {
        Add-Content -LiteralPath $logPath -Value ('{0} INFO updater: {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message) -Encoding UTF8
    }
    catch { }
}

function Test-SafeZipEntry {
    param([Parameter(Mandatory = $true)][string]$EntryName)
    $normalized = $EntryName.Replace('/', '\')
    if ([string]::IsNullOrWhiteSpace($normalized) -or [IO.Path]::IsPathRooted($normalized)) { return $false }
    if ($normalized -match '(^|[\\])\.\.?($|[\\])' -or $normalized.Contains(':')) { return $false }
    return $true
}

function Get-ValidatedDownloadUri {
    param([Parameter(Mandatory = $true)][string]$Uri)
    $parsed = $null
    if (-not [Uri]::TryCreate($Uri,[UriKind]::Absolute,[ref]$parsed) -or
        $parsed.Scheme -ne 'https' -or $parsed.Host -notin @('github.com', 'objects.githubusercontent.com') -or
        $parsed.UserInfo) {
        throw 'Refusing release download from an unexpected URL.'
    }
    return $parsed
}

function Get-StagedPackagePath {
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$ResolvedInstallPath)
    $item = Get-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
    if ($null -eq $item -or $item.PSIsContainer -or
        $item.Directory.Parent.FullName.TrimEnd('\') -ne $ResolvedInstallPath.TrimEnd('\') -or
        $item.Directory.Name -cnotmatch '^\.OneDriveSyncMonitor-update-[0-9a-f]{32}$') {
        throw "Refusing release package outside the update staging folder: $Path"
    }
    return $item.FullName
}

function Get-Sha256Hex {
    param([Parameter(Mandatory = $true)][string]$Path)
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $algorithm.ComputeHash([IO.File]::ReadAllBytes($Path))
        return (($bytes | ForEach-Object { $_.ToString('x2') }) -join '')
    }
    finally { $algorithm.Dispose() }
}

function Remove-SafeStage {
    if ($null -eq $stagePath -or -not (Test-Path -LiteralPath $stagePath)) { return }
    $resolvedInstall = (Resolve-Path -LiteralPath $InstallPath).Path.TrimEnd('\')
    $resolvedStage = (Resolve-Path -LiteralPath $stagePath).Path
    if (-not $resolvedStage.StartsWith($resolvedInstall + '\.', [StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to remove unexpected staging path: $resolvedStage"
    }
    Remove-Item -LiteralPath $resolvedStage -Recurse -Force
}

function Test-UpdatePayload {
    param([string]$ExtractPath,[string]$Tag,[string]$Variant)
    $versionMatch=[regex]::Match($Tag,'^v?(?<version>\d+\.\d+\.\d+)$')
    if(-not $versionMatch.Success){throw 'Release tag is not an exact semantic version.'}
    $required=@('version.json','Install-OneDriveSyncMonitor.ps1','Uninstall-OneDriveSyncMonitor.ps1',
        'Manage-OneDriveSyncMonitorInstances.ps1','OneDriveSyncMonitor.ps1','OneDriveCloudBackup.ps1',
        'MultiLibrarySync.ps1','Manage-OneDriveSyncMonitorUi.ps1','OneDriveSyncMonitorTray.exe',
        'Update-OneDriveSyncMonitor.ps1','Find-CompanyBackupSource.ps1','New-CloudBackupCertificate.ps1',
        'OneClick-Setup.ps1','OneClick-Setup.cmd','OneClick-Uninstall.cmd')
    if($Variant -eq 'MultiLibrary'){
        $required+=@('Setup-MultiLibrarySync.ps1','Setup-MultiLibrarySync.cmd',
            'Setup-CompanyOneDrive.ps1','Graph.Authentication.zip','GraphDependency.json')
    }
    foreach($file in $required){
        if(-not(Test-Path -LiteralPath (Join-Path $ExtractPath $file) -PathType Leaf)){throw "Release is missing required file: $file"}
    }
    $version=[string](Get-Content -LiteralPath (Join-Path $ExtractPath 'version.json') -Raw | ConvertFrom-Json).version
    if($version -cne $versionMatch.Groups['version'].Value){throw 'Release tag and packaged version disagree.'}
}

function Get-InstalledVersion {
    try { return [string]([IO.File]::ReadAllText((Join-Path $InstallPath 'version.json')) | ConvertFrom-Json).version } catch { return '' }
}

function Save-UpdateStatus {
    param([Parameter(Mandatory = $true)][string]$Result, [string]$Detail)
    $path = Join-Path $InstallPath 'update-status.json'
    $status = [ordered]@{}
    try { foreach ($property in ([IO.File]::ReadAllText($path) | ConvertFrom-Json).PSObject.Properties) { $status[$property.Name] = $property.Value } } catch { }
    # AttemptUtc, TargetVersion and Trigger stay as the monitor wrote them: its retry back-off is keyed on them.
    foreach ($default in @(@('AttemptUtc', $startedUtc), @('TargetVersion', $targetVersion), @('Trigger', 'Manual'))) {
        if ([string]::IsNullOrWhiteSpace([string]$status[$default[0]])) { $status[$default[0]] = $default[1] }
    }
    # A deferred install changed nothing, so it is no attempt: the monitor's 6-hour back-off after a
    # failed attempt must not hold it back.
    if ($Result -eq 'Deferred') { $status['AttemptUtc'] = '' }
    $status['CheckedUtc'] = [DateTime]::UtcNow.ToString('o')
    $status['CurrentVersion'] = Get-InstalledVersion
    $status['Result'] = $Result
    $status['Detail'] = $Detail
    $temporary = $path + '.tmp'
    [IO.File]::WriteAllText($temporary, ($status | ConvertTo-Json))
    if (Test-Path -LiteralPath $path) { [IO.File]::Replace($temporary, $path, [NullString]::Value) } else { [IO.File]::Move($temporary, $path) }
}

if($LoadFunctionsOnly){return}

$fromVersion = Get-InstalledVersion
$installLock = $null
$result = 'Failed'
$detail = ''
try {
    if (-not (Test-Path -LiteralPath $InstallPath)) { throw "Install folder does not exist: $InstallPath" }
    $resolvedInstallPath = (Resolve-Path -LiteralPath $InstallPath).Path
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    if ($PackagePath) {
        $zipPath = Get-StagedPackagePath -Path $PackagePath -ResolvedInstallPath $resolvedInstallPath
        $stagePath = Split-Path -Parent $zipPath
    }
    else {
        $downloadUri = Get-ValidatedDownloadUri -Uri $DownloadUrl
        $stagePath = Join-Path $resolvedInstallPath ('.OneDriveSyncMonitor-update-' + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $stagePath -Force | Out-Null
        $zipPath = Join-Path $stagePath 'release.zip'
        Invoke-WebRequest -Uri $downloadUri -Headers @{ 'User-Agent' = 'OneDriveSyncMonitor updater' } -OutFile $zipPath -UseBasicParsing -TimeoutSec 60
    }
    $actualHash = Get-Sha256Hex -Path $zipPath
    if ($actualHash -ine $ExpectedSha256) {
        throw "Release checksum mismatch. Expected $ExpectedSha256, received $actualHash."
    }

    $extractPath = Join-Path $stagePath 'extracted'
    New-Item -ItemType Directory -Path $extractPath -Force | Out-Null
    $archive = [IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        foreach ($entry in $archive.Entries) {
            if (-not (Test-SafeZipEntry -EntryName $entry.FullName)) { throw "Unsafe ZIP entry: $($entry.FullName)" }
            if ($entry.FullName.EndsWith('/')) { continue }
            $destination = Join-Path $extractPath ($entry.FullName.Replace('/', '\'))
            $destinationParent = Split-Path -Parent $destination
            New-Item -ItemType Directory -Path $destinationParent -Force | Out-Null
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $destination, $true)
        }
    }
    finally { $archive.Dispose() }

    Test-UpdatePayload -ExtractPath $extractPath -Tag $ReleaseTag -Variant $PackageVariant

    # This installed version verifies the new one and rolls it back, not the release being tried:
    # its code already runs on this server, and a broken release cannot break its own rollback.
    # PowerShell parsed this whole script at start, so the install may replace the file under it.
    . (Join-Path $resolvedInstallPath 'Manage-OneDriveSyncMonitorInstances.ps1')
    # One install, repair or rollback at a time for this user, held until the rollback below is done; the
    # installer this runs takes the same lock again on this thread.
    $installLock = Enter-OneDriveMonitorInstallLock
    if (-not $installLock) { throw [OperationCanceledException]::new('Another OneDrive Sync Monitor install, repair or rollback is running for this user; the update waits until it has finished.') }
    # A backup left by an update that got as far as starting its version is stale: that version runs
    # now. Rolling back to it after this install failed would go back two versions.
    $leftover = Read-OneDriveMonitorJournal -InstallPath $resolvedInstallPath
    if ($leftover -and $leftover.Phase -eq 'Installed') { Remove-OneDriveMonitorPrevious -InstallPath $resolvedInstallPath }
    if ($MonitorPid -gt 0) {
        try { Wait-Process -Id $MonitorPid -Timeout 90 -ErrorAction Stop } catch { Write-UpdaterLog "monitor process $MonitorPid did not exit before timeout; continuing" }
    }
    $monitorLog = Join-Path $resolvedInstallPath 'monitor.log'
    $logOffset = if (Test-Path -LiteralPath $monitorLog -PathType Leaf) { (Get-Item -LiteralPath $monitorLog).Length } else { 0 }
    $installError = ''
    try {
        if ($PackageVariant -eq 'MultiLibrary') {
            & (Join-Path $extractPath 'Setup-MultiLibrarySync.ps1') -PreflightOnly | Out-Null
            & (Join-Path $extractPath 'Setup-MultiLibrarySync.ps1') -InstallPath $resolvedInstallPath -FromUpdater -SupervisorWaitSeconds $SupervisorWaitSeconds | Out-Null
        } else {
            & (Join-Path $extractPath 'Install-OneDriveSyncMonitor.ps1') -InstallPath $resolvedInstallPath -FromUpdater -SupervisorWaitSeconds $SupervisorWaitSeconds | Out-Null
        }
    }
    catch [OperationCanceledException] { $result = 'Deferred'; $detail = $_.Exception.Message }
    catch { $installError = "install failed: $($_.Exception.Message)" }
    if ($result -ne 'Deferred') {
        if (-not $installError) {
            try {
                if (-not (Wait-OneDriveMonitorStart -InstallPath $resolvedInstallPath -Version $targetVersion -LogOffset $logOffset -TimeoutSeconds $VerifySeconds)) {
                    $installError = "version $targetVersion did not log its start within $VerifySeconds s"
                }
            }
            catch { $installError = "verification failed: $($_.Exception.Message)" }
        }
        if (-not $installError) {
            $result = 'Updated'
            $detail = "updated from $fromVersion to $targetVersion"
            try { Remove-OneDriveMonitorPrevious -InstallPath $resolvedInstallPath } catch { Write-UpdaterLog "WARN previous version left in .previous: $($_.Exception.Message)" }
        }
        else {
            $rollbackFailures = @()
            try { $rollbackFailures = @(Undo-OneDriveMonitorUpdate -InstallPath $resolvedInstallPath -SupervisorWaitSeconds $SupervisorWaitSeconds) }
            catch { $rollbackFailures = @($_.Exception.Message) }
            $detail = $installError + '; ' + $(if ($rollbackFailures.Count) { 'rollback incomplete: ' + ($rollbackFailures -join '; ') } else { "rolled back to $fromVersion" })
        }
    }
    Write-UpdaterLog ('{0} ({1} release {2}): {3}' -f $result, $Repository, $ReleaseTag, $detail)
}
catch [OperationCanceledException] {
    $result = 'Deferred'
    $detail = $_.Exception.Message
    Write-UpdaterLog ('{0} ({1} release {2}): {3}' -f $result, $Repository, $ReleaseTag, $detail)
}
catch {
    $detail = $_.Exception.Message
    Write-UpdaterLog "update failed: $detail"
}
finally {
    # Whatever happened, a monitor runs afterwards: the old one exited to hand over to this updater.
    if ($MonitorPid -gt 0) { try { Wait-Process -Id $MonitorPid -Timeout 90 -ErrorAction Stop } catch { } }
    try {
        if (-not (Get-Command Start-OneDriveMonitor -ErrorAction SilentlyContinue)) { . (Join-Path $InstallPath 'Manage-OneDriveSyncMonitorInstances.ps1') }
        # Never in the middle of another install: that one starts the monitor when it is done. Waits for
        # it, at most 10 min (an install takes a few minutes; a setup left open at a prompt must not keep
        # the server unmonitored), then makes sure a monitor runs.
        if ($null -eq $installLock) { $installLock = Enter-OneDriveMonitorInstallLock -WaitSeconds 600 }
        Start-OneDriveMonitor -InstallPath $InstallPath
    }
    catch { Write-UpdaterLog "monitor restart failed: $($_.Exception.Message)" }
    try { Save-UpdateStatus -Result $result -Detail $detail } catch { Write-UpdaterLog "update status not saved: $($_.Exception.Message)" }
    if ($installLock) { Exit-OneDriveMonitorInstallLock $installLock }
    Remove-SafeStage
}
