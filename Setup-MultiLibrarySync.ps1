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
    if($null -eq $config.AutoUpdateEnabled){return $true}
    return -not [bool]$config.AutoUpdateEnabled
}

if($LoadFunctionsOnly){return}
foreach($name in @('Install-OneDriveSyncMonitor.ps1','MultiLibrarySync.ps1','Find-CompanyBackupSource.ps1')) {
    if(-not(Test-Path -LiteralPath (Join-Path $PSScriptRoot $name) -PathType Leaf)){throw "Incomplete multi-library installer: $name"}
}
$mappings=@(& (Join-Path $PSScriptRoot 'MultiLibrarySync.ps1') -DiscoverOnly)
if(-not @($mappings | Where-Object Status -eq 'Discovered').Count){throw 'No safe, verified local library mapping was found.'}
$mappings | Select-Object Name,SourceRoot,LibraryWebUrl,Status | Format-Table -AutoSize
if($PreflightOnly){return}
$disableAutoUpdate=Get-MultiLibraryDisableAutoUpdate -InstallPath $InstallPath
if(Test-Path -LiteralPath (Join-Path $PSScriptRoot 'Graph.Authentication.zip') -PathType Leaf){
    if(-not(Test-Path -LiteralPath (Join-Path $PSScriptRoot 'Setup-CompanyOneDrive.ps1') -PathType Leaf)){throw 'Dependency initializer is missing.'}
    . (Join-Path $PSScriptRoot 'Setup-CompanyOneDrive.ps1') -LoadFunctionsOnly
    Initialize-CompanyDependency -InstallPath $InstallPath
} else {
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
}
# A person running this setup turns sync on; an update keeps it as it was. Either way a pause stays paused.
& (Join-Path $PSScriptRoot 'Install-OneDriveSyncMonitor.ps1') -InstallPath $InstallPath -EnableMultiLibrary:(-not $FromUpdater) -DisableAutoUpdate:$disableAutoUpdate `
    -FromUpdater:$FromUpdater -SupervisorWaitSeconds $SupervisorWaitSeconds
Write-Host 'Discovery is active. Cloud read/write status is reported per library; sign-in and write probes are separate.'
