[CmdletBinding()]
param(
    [switch]$PreflightOnly,
    [switch]$LoadFunctionsOnly,
    [string]$InstallPath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor'),
    # Set by the updater: sync is turned on only if it was on before the update.
    [switch]$FromUpdater,
    [int]$SupervisorWaitSeconds = 180
)
$ErrorActionPreference='Stop'

function Get-MultiLibraryDisableAutoUpdate {
    param([string]$InstallPath)
    $configPath=Join-Path $InstallPath 'config.json'
    if(-not(Test-Path -LiteralPath $configPath -PathType Leaf)){return $true}
    $config=Get-Content -LiteralPath $configPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    # Turned off only because an earlier update failed (AutoUpdateOffReason): this setup is the retry, and
    # the installer turns them back on when it succeeds (and removes the reason only then).
    if(-not [string]::IsNullOrWhiteSpace([string]$config.AutoUpdateOffReason)){return $false}
    if($null -eq $config.AutoUpdateEnabled){return $true}
    return -not [bool]$config.AutoUpdateEnabled
}

if($LoadFunctionsOnly){return}
$installLock=$null
$startedByUpdater=[bool]$FromUpdater
try {
    foreach($name in @('Install-OneDriveSyncMonitor.ps1','MultiLibrarySync.ps1','Find-CompanyBackupSource.ps1')) {
        if(-not(Test-Path -LiteralPath (Join-Path $PSScriptRoot $name) -PathType Leaf)){throw "Incomplete multi-library installer: $name"}
    }
    . (Join-Path $PSScriptRoot 'Manage-OneDriveSyncMonitorInstances.ps1')
    # Updaters before 1.8.0 do not pass -FromUpdater: they run the release from the install's staging folder.
    $startedByUpdater=$FromUpdater -or (Test-OneDriveMonitorUpdateStage -PackageRoot $PSScriptRoot -InstallPath $InstallPath)
    $mappings=@(& (Join-Path $PSScriptRoot 'MultiLibrarySync.ps1') -DiscoverOnly)
    if(-not @($mappings | Where-Object Status -eq 'Discovered').Count){throw 'No safe, verified local library mapping was found.'}
    $mappings | Select-Object Name,SourceRoot,LibraryWebUrl,Status | Format-Table -AutoSize
    if($PreflightOnly){return}
    # One install at a time for this user; the installer below takes the same lock again.
    $installLock=Enter-OneDriveMonitorInstallLock
    if(-not $installLock){throw [OperationCanceledException]::new('Another OneDrive Sync Monitor install, repair or rollback is running for this user. Nothing was changed; run setup again when it has finished.')}
    $disableAutoUpdate=Get-MultiLibraryDisableAutoUpdate -InstallPath $InstallPath
    if(Test-Path -LiteralPath (Join-Path $PSScriptRoot 'Graph.Authentication.zip') -PathType Leaf){
        if(-not(Test-Path -LiteralPath (Join-Path $PSScriptRoot 'Setup-CompanyOneDrive.ps1') -PathType Leaf)){throw 'Dependency initializer is missing.'}
        . (Join-Path $PSScriptRoot 'Setup-CompanyOneDrive.ps1') -LoadFunctionsOnly
        Initialize-CompanyDependency -InstallPath $InstallPath
    } else {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    }
}
catch {
    # Nothing was installed yet, so nothing is rolled back; but a monitor before 1.8.0 that started this
    # update would start it again at every start.
    if($startedByUpdater -and $_.Exception -isnot [OperationCanceledException] -and (Get-Command Stop-OneDriveMonitorLegacyUpdateRetry -ErrorAction SilentlyContinue)){
        $targetVersion=''
        try{$targetVersion=[string]([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'version.json')) | ConvertFrom-Json).version}catch{}
        Stop-OneDriveMonitorLegacyUpdateRetry -InstallPath $InstallPath -PackageRoot $PSScriptRoot -TargetVersion $targetVersion -Reason $_.Exception.Message
    }
    if($installLock){Exit-OneDriveMonitorInstallLock $installLock}
    throw
}
try {
    # A person running this setup turns sync on; an update keeps it as it was. Either way a pause stays paused.
    & (Join-Path $PSScriptRoot 'Install-OneDriveSyncMonitor.ps1') -InstallPath $InstallPath -EnableMultiLibrary:(-not $FromUpdater) -DisableAutoUpdate:$disableAutoUpdate `
        -FromUpdater:$FromUpdater -SupervisorWaitSeconds $SupervisorWaitSeconds
}
finally { Exit-OneDriveMonitorInstallLock $installLock }
Write-Host 'Discovery is active. Cloud read/write status is reported per library; sign-in and write probes are separate.'
