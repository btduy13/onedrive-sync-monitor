[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [switch]$MultiLibrary,
    # Build-time only. End users do not install or select a module.
    [string]$GraphModulePath = ''
)
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Path $out -Force | Out-Null
# Stage outside the output folder: the output folder is often inside OneDrive, and a
# staging tree there gets synced (and raced) by both OneDrive and this app.
$stage = Join-Path ([IO.Path]::GetTempPath()) ('OneDriveSyncMonitor-build-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $stage | Out-Null
$payload = @('OneClick-Setup.cmd','OneClick-Setup.ps1','OneClick-Uninstall.cmd',
    'Install-OneDriveSyncMonitor.ps1','Uninstall-OneDriveSyncMonitor.ps1','Manage-OneDriveSyncMonitorInstances.ps1',
    'OneDriveSyncMonitor.ps1','OneDriveCloudBackup.ps1','MultiLibrarySync.ps1','Manage-OneDriveSyncMonitorUi.ps1','New-CloudBackupCertificate.ps1',
    'OneDriveSyncMonitorTray.exe','Update-OneDriveSyncMonitor.ps1','version.json',
    'Setup-MultiLibrarySync.cmd','Setup-MultiLibrarySync.ps1',
    'Company-Setup.cmd','Setup-CompanyOneDrive.ps1','Find-CompanyBackupSource.ps1',
    'Register-CompanyBackupCredential.ps1',
    'README-CompanyInstaller.md','README-MultiLibrary.md')
foreach ($name in $payload) {
    # The tray is compiled from the current sources below, never copied: an exe left in the
    # source folder can be any older build.
    if ($name -eq 'OneDriveSyncMonitorTray.exe') { continue }
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot $name) -Destination (Join-Path $stage $name) -ErrorAction Stop
}
& (Join-Path $PSScriptRoot 'Build-TrayApp.ps1') -OutputPath (Join-Path $stage 'OneDriveSyncMonitorTray.exe') | Out-Null
if (-not (Test-Path -LiteralPath (Join-Path $stage 'OneDriveSyncMonitorTray.exe') -PathType Leaf)) { throw 'The tray app was not built.' }
$dependencyRoot = Join-Path $stage 'dependency'
$moduleRoot = Join-Path $dependencyRoot 'Microsoft.Graph.Authentication'
New-Item -ItemType Directory -Path $moduleRoot -Force | Out-Null
if ($GraphModulePath) {
    $metadata = Import-PowerShellDataFile (Join-Path $GraphModulePath 'Microsoft.Graph.Authentication.psd1')
    if ([string]$metadata.ModuleVersion -ne '2.41.0') { throw 'Expected Graph.Authentication 2.41.0 for this package.' }
    Copy-Item -LiteralPath $GraphModulePath -Destination (Join-Path $moduleRoot '2.41.0') -Recurse -Force
} else {
    # Explicit official gallery URL; don't use an arbitrary locally reconfigured repository.
    $gallery = Get-PSRepository -Name PSGallery -ErrorAction Stop
    if ($gallery.SourceLocation.TrimEnd('/') -ne 'https://www.powershellgallery.com/api/v2') { throw 'PSGallery source differs from the official gallery.' }
    Save-Module Microsoft.Graph.Authentication -RequiredVersion '2.41.0' -Repository PSGallery -Path $dependencyRoot -AcceptLicense -Force -ErrorAction Stop
}
$dependencyZip = Join-Path $stage 'Graph.Authentication.zip'
Compress-Archive -LiteralPath $moduleRoot -DestinationPath $dependencyZip -CompressionLevel Optimal
@{ Version='2.41.0'; Sha256=(Get-FileHash -LiteralPath $dependencyZip -Algorithm SHA256).Hash } |
    ConvertTo-Json | Set-Content -LiteralPath (Join-Path $stage 'GraphDependency.json') -Encoding UTF8
$version = (Get-Content -LiteralPath (Join-Path $stage 'version.json') -Raw | ConvertFrom-Json).version
$packageBase = if($MultiLibrary){"OneDriveSyncMonitor-MultiLibrary-AllInOne-v$version"}else{"OneDriveSyncMonitor-AspectDesign-AllInOne-v$version"}
$zipPath = Join-Path $out ($packageBase + '.zip')
if (Test-Path -LiteralPath $zipPath) { throw "Refusing to overwrite $zipPath" }
$zipFiles = @($payload | ForEach-Object { Join-Path $stage $_ }) +
    @($dependencyZip, (Join-Path $stage 'GraphDependency.json'))
Compress-Archive -LiteralPath $zipFiles -DestinationPath $zipPath -CompressionLevel Optimal

# IExpress packages are often blocked by application-control policies and can
# report success without launching their extracted command. Ship a self-contained
# PowerShell installer as the dependable one-file alternative. It embeds the
# exact ZIP payload, verifies its SHA-256 before extraction, and has no prompts.
$zipHash = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
$portablePath = Join-Path $out ($packageBase + '-PowerShell-OneClick.ps1')
if (Test-Path -LiteralPath $portablePath) { throw "Refusing to overwrite $portablePath" }
$payloadBase64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($zipPath))
$payloadChunks = @([regex]::Matches($payloadBase64, '.{1,120}') | ForEach-Object { "    '$($_.Value)'" })
$portableTemplate = @'
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$expectedSha256 = '__EXPECTED_SHA256__'
$payloadBase64 = @(
__PAYLOAD_CHUNKS__
) -join ''

function Get-PortableSha256 {
    param([Parameter(Mandatory=$true)][string]$Path)
    $stream = [IO.File]::OpenRead($Path)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        return ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-', '').ToLowerInvariant()
    }
    finally {
        $sha.Dispose()
        $stream.Dispose()
    }
}

$cacheRoot = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\installer-cache'
$runRoot = Join-Path $cacheRoot ('v__VERSION__-' + [guid]::NewGuid().ToString('N'))
try {
    New-Item -ItemType Directory -Path $runRoot -Force | Out-Null
    $archive = Join-Path $runRoot 'payload.zip'
    [IO.File]::WriteAllBytes($archive, [Convert]::FromBase64String($payloadBase64))
    if ((Get-PortableSha256 -Path $archive) -ne $expectedSha256) {
        throw 'Embedded installer payload failed SHA-256 verification.'
    }

    $payloadRoot = Join-Path $runRoot 'payload'
    Expand-Archive -LiteralPath $archive -DestinationPath $payloadRoot -Force
    foreach ($required in @('Setup-MultiLibrarySync.ps1', 'Install-OneDriveSyncMonitor.ps1', 'Graph.Authentication.zip', 'GraphDependency.json')) {
        if (-not (Test-Path -LiteralPath (Join-Path $payloadRoot $required) -PathType Leaf)) {
            throw "Verified installer payload is missing $required."
        }
    }

    $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    if (-not (Test-Path -LiteralPath $powershell -PathType Leaf)) { throw 'Windows PowerShell 5.1 is required.' }
    & $powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $payloadRoot 'Setup-MultiLibrarySync.ps1')
    if ($LASTEXITCODE -ne 0) { throw "Setup-MultiLibrarySync.ps1 failed with exit code $LASTEXITCODE." }
    Write-Host 'OneDrive Sync Monitor was installed successfully.' -ForegroundColor Green
}
catch {
    Write-Error "OneDrive Sync Monitor installation failed: $($_.Exception.Message)"
    exit 1
}
finally {
    # Failed or not, this run's extraction goes (a retry runs the one-file installer again), and only it:
    # the run folder, inside the installer cache.
    if (Test-Path -LiteralPath $runRoot) {
        $cachePrefix = [IO.Path]::GetFullPath($cacheRoot).TrimEnd('\') + '\'
        $resolvedRunRoot = [IO.Path]::GetFullPath($runRoot)
        if ($resolvedRunRoot.StartsWith($cachePrefix, [StringComparison]::OrdinalIgnoreCase)) {
            Remove-Item -LiteralPath $resolvedRunRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}
'@
$portableScript = $portableTemplate.Replace('__EXPECTED_SHA256__', $zipHash).
    Replace('__VERSION__', $version).
    Replace('__PAYLOAD_CHUNKS__', ($payloadChunks -join [Environment]::NewLine))
[IO.File]::WriteAllText($portablePath, $portableScript, (New-Object Text.UTF8Encoding($false)))

foreach ($file in @(
    $zipPath,
    $portablePath
)) {
    $hash = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLowerInvariant()
    Set-Content -LiteralPath ($file + '.sha256') -Value ("$hash  $(Split-Path -Leaf $file)") -Encoding ASCII
}
Write-Host "Installer ZIP: $zipPath"
Write-Host "Verified PowerShell one-file installer: $portablePath"
Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
