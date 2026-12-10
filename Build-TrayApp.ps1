[CmdletBinding()]
param([string]$OutputPath = '')
$ErrorActionPreference = 'Stop'
if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot 'OneDriveSyncMonitorTray.exe' }
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) { throw "C# compiler not found: $csc" }
$references = @('System.dll','System.Core.dll','System.Drawing.dll','System.Management.dll','System.Windows.Forms.dll') | ForEach-Object { '/reference:' + $_ }
# The icon builder and the icon are intermediates: keep them out of the source folder, and
# unique per build so two builds at once (tests run in parallel) cannot collide.
$buildFolder=Join-Path ([IO.Path]::GetTempPath()) ('OneDriveSyncMonitor-build-'+[guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $buildFolder -Force | Out-Null
$iconBuilder=Join-Path $buildFolder 'Build-AppIcon.exe'
$iconPath=Join-Path $buildFolder 'OneDriveSyncMonitor.ico'
try {
& $csc /nologo /target:exe /optimize+ /out:$iconBuilder /reference:System.Drawing.dll (Join-Path $PSScriptRoot 'AppLogo.cs') (Join-Path $PSScriptRoot 'Build-AppIcon.cs')
if ($LASTEXITCODE -ne 0) { throw "Icon build failed: $LASTEXITCODE" }
& $iconBuilder $iconPath
if ($LASTEXITCODE -ne 0) { throw "Icon generation failed: $LASTEXITCODE" }
& $csc /nologo /target:winexe /optimize+ "/win32icon:$iconPath" /out:$OutputPath @references (Join-Path $PSScriptRoot 'AppLogo.cs') (Join-Path $PSScriptRoot 'OneDriveSyncMonitorTray.cs') (Join-Path $PSScriptRoot 'DashboardForm.Operations.cs')
if ($LASTEXITCODE -ne 0) { throw "Tray build failed: $LASTEXITCODE" }
Write-Host "Created $OutputPath"
}
finally { Remove-Item -LiteralPath $buildFolder -Recurse -Force -ErrorAction SilentlyContinue }
