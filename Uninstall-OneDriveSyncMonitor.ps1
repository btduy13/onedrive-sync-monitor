[CmdletBinding()]
param(
    [switch]$RemoveFiles,
    [switch]$RemoveProgramFiles,
    # With -RemoveFiles, also delete recovery\, where local files replaced by a sync were kept.
    [switch]$IncludeRecoveredFiles,
    [string]$InstallPath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor')
)

$ErrorActionPreference = 'Stop'
if ($RemoveFiles -and $RemoveProgramFiles) { throw 'Choose only one file-removal mode.' }
# recovery\ can hold the only copy of a user's file; refuse before anything is stopped.
$recovery = Join-Path $InstallPath 'recovery'
if ($RemoveFiles -and -not $IncludeRecoveredFiles -and (Test-Path -LiteralPath $recovery)) {
    $kept = @(Get-ChildItem -LiteralPath $recovery -File -Recurse -Force -ErrorAction Stop)
    if ($kept.Count) {
        throw "$recovery holds $($kept.Count) file(s) kept when local files were replaced. Copy them somewhere safe first, or run again with -IncludeRecoveredFiles to delete them with everything else."
    }
}
$manager = Join-Path $PSScriptRoot 'Manage-OneDriveSyncMonitorInstances.ps1'
if (-not (Test-Path -LiteralPath $manager -PathType Leaf)) { throw "Missing instance cleanup helper: $manager" }
. $manager
Stop-OneDriveMonitorInstances -InstallPath $InstallPath
Write-Host 'Stopped the monitor, sync and tray, and removed the owned scheduled task and Startup entries (if present).'
# Remove only the shortcuts this installer created, and only if they point at this install.
foreach ($shortcutPath in @(
    (Join-Path ([Environment]::GetFolderPath('Desktop')) 'OneDrive Sync Monitor.lnk'),
    (Join-Path ([Environment]::GetFolderPath('Programs')) 'OneDrive Sync Monitor.lnk'))) {
    if (-not (Test-Path -LiteralPath $shortcutPath -PathType Leaf)) { continue }
    try {
        $target = (New-Object -ComObject WScript.Shell).CreateShortcut($shortcutPath).TargetPath
        if ($target -ieq (Join-Path $InstallPath 'OneDriveSyncMonitorTray.exe')) { Remove-Item -LiteralPath $shortcutPath -Force; Write-Host "Removed shortcut: $shortcutPath" }
    } catch { Write-Warning "Shortcut was not removed: $shortcutPath" }
}

if ($RemoveFiles) {
    if (-not (Test-SafeMonitorInstallPath -InstallPath $InstallPath)) { throw 'Refusing to remove an unsafe or broad path.' }
    if (Test-Path -LiteralPath $InstallPath) {
        if ((Get-Item -LiteralPath $InstallPath).Attributes -band [IO.FileAttributes]::ReparsePoint) {
            throw 'Refusing to recursively remove a reparse-point install folder.'
        }
        Remove-Item -LiteralPath $InstallPath -Recurse -Force
        Write-Host "Removed monitor files: $InstallPath"
    }
}
elseif ($RemoveProgramFiles) {
    foreach ($name in Get-OneDriveMonitorProgramFiles) {
        $path = Join-Path $InstallPath $name
        if (Test-Path -LiteralPath $path -PathType Leaf) { Remove-Item -LiteralPath $path -Force -ErrorAction Stop }
    }
    Remove-OneDriveMonitorPrevious -InstallPath $InstallPath
    # Only this installer's content-addressed SDK directories are app code.
    $resolvedInstall = [IO.Path]::GetFullPath($InstallPath).TrimEnd('\')
    foreach ($runtime in @(Get-ChildItem -LiteralPath $InstallPath -Directory -ErrorAction Stop | Where-Object Name -Match '^GraphRuntime-[a-f0-9]{16}(?:-[a-f0-9]{32})?$')) {
        if ([IO.Path]::GetDirectoryName($runtime.FullName) -ine $resolvedInstall -or
            ($runtime.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw 'Refusing to remove an unexpected Graph runtime location.'
        }
        $links = @(Get-ChildItem -LiteralPath $runtime.FullName -Recurse -Force | Where-Object { $_.Attributes -band [IO.FileAttributes]::ReparsePoint })
        if ($links.Count) { throw 'Graph runtime contains reparse points; IT must inspect it before removal.' }
        Remove-Item -LiteralPath $runtime.FullName -Recurse -Force -ErrorAction Stop
    }
    $runtimePointer = Join-Path $InstallPath 'graph-runtime.json'
    if (Test-Path -LiteralPath $runtimePointer -PathType Leaf) { Remove-Item -LiteralPath $runtimePointer -Force }
    Write-Host "Removed known program files from $InstallPath. Config, backup state, recovered files and logs were kept."
}
else {
    Write-Host "Monitor files were kept at $InstallPath. Use -RemoveProgramFiles to remove code but keep data."
}
