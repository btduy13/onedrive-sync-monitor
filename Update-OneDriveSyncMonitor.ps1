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
    [switch]$LoadFunctionsOnly
)

$ErrorActionPreference = 'Stop'
$logPath = Join-Path $InstallPath 'monitor.log'
$stagePath = $null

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

function Start-InstalledMonitor {
    $monitorPath=Join-Path $InstallPath 'OneDriveSyncMonitor.ps1'
    $configPath=Join-Path $InstallPath 'config.json'
    if(-not(Test-Path -LiteralPath $monitorPath -PathType Leaf) -or -not(Test-Path -LiteralPath $configPath -PathType Leaf)){return}
    # A failed install restores the previous scheduled task itself; do not start a second monitor.
    $running=@(Get-CimInstance Win32_Process -Filter "Name = 'powershell.exe' OR Name = 'pwsh.exe'" -ErrorAction SilentlyContinue |
        Where-Object { ([string]$_.CommandLine).IndexOf($monitorPath,[StringComparison]::OrdinalIgnoreCase) -ge 0 })
    if($running.Count){Write-UpdaterLog 'monitor already running after failed update; not starting another'; return}
    if([string]::IsNullOrWhiteSpace($PowerShellPath)){$PowerShellPath=Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'}
    $restartArguments='-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{0}" -ConfigPath "{1}"' -f $monitorPath,$configPath
    Start-Process -FilePath $PowerShellPath -ArgumentList $restartArguments -WorkingDirectory $InstallPath -WindowStyle Hidden | Out-Null
}

if($LoadFunctionsOnly){return}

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

    if ($MonitorPid -gt 0) {
        try { Wait-Process -Id $MonitorPid -Timeout 90 -ErrorAction Stop } catch { Write-UpdaterLog "monitor process $MonitorPid did not exit before timeout; continuing" }
    }

    if($PackageVariant -eq 'MultiLibrary'){
        & (Join-Path $extractPath 'Setup-MultiLibrarySync.ps1') -PreflightOnly | Out-Null
        & (Join-Path $extractPath 'Setup-MultiLibrarySync.ps1') | Out-Null
    } else {
        & (Join-Path $extractPath 'Install-OneDriveSyncMonitor.ps1') -InstallPath $resolvedInstallPath | Out-Null
    }
    Write-UpdaterLog "updated from $Repository release $ReleaseTag"
}
catch {
    Write-UpdaterLog "update failed: $($_.Exception.Message)"
    if($MonitorPid -gt 0){try{Wait-Process -Id $MonitorPid -Timeout 90 -ErrorAction Stop}catch{}}
    if($MonitorPid -gt 0 -and (Get-Process -Id $MonitorPid -ErrorAction SilentlyContinue)){
        Write-UpdaterLog 'previous monitor still runs; not starting a duplicate after update failure'
        return
    }
    try{Start-InstalledMonitor}catch{Write-UpdaterLog "monitor restart after failed update also failed: $($_.Exception.Message)"}
}
finally {
    Remove-SafeStage
}
