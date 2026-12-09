param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# Everything runs under a temp folder with a fake, unsigned gh.exe; GitHub is never contacted
# and no installer runs (the test packages fail the updater's payload check on purpose).
$testRoot = Join-Path $env:TEMP ('OdsmGhUpdate-' + [guid]::NewGuid().ToString('N'))
$install = Join-Path $testRoot 'install'
$data = Join-Path $testRoot 'data'
$assets = Join-Path $testRoot 'assets'
New-Item -ItemType Directory -Path $install, $data, $assets -Force | Out-Null
foreach ($name in @('OneDriveSyncMonitor.ps1', 'Update-OneDriveSyncMonitor.ps1')) {
    Copy-Item -LiteralPath (Join-Path $SourceRoot $name) -Destination $install
}
Set-Content -LiteralPath (Join-Path $install 'version.json') -Value '{"version":"1.0.0"}' -Encoding ASCII

# Fake gh: logs its arguments and the no-prompt variables, then acts by FAKEGH_MODE.
$fakeGh = Join-Path $testRoot 'gh.exe'
Add-Type -OutputType ConsoleApplication -OutputAssembly $fakeGh -TypeDefinition @'
using System; using System.IO; using System.Threading;
public static class FakeGh {
    public static int Main(string[] args) {
        string mode = Environment.GetEnvironmentVariable("FAKEGH_MODE");
        File.AppendAllText(Environment.GetEnvironmentVariable("FAKEGH_LOG"), string.Join("|", args) +
            " prompt=" + Environment.GetEnvironmentVariable("GH_PROMPT_DISABLED") +
            " notifier=" + Environment.GetEnvironmentVariable("GH_NO_UPDATE_NOTIFIER") + Environment.NewLine);
        if (args[0] == "auth") {
            if (mode == "signedout") { Console.Error.WriteLine("You are not logged into any GitHub hosts."); return 1; }
            return 0;
        }
        if (mode == "hang") { Thread.Sleep(60000); return 0; }
        string assets = Environment.GetEnvironmentVariable("FAKEGH_ASSETS");
        if (args[1] == "view") { Console.Write(File.ReadAllText(Path.Combine(assets, "release.json"))); return 0; }
        string dir = null;
        for (int i = 0; i < args.Length - 1; i++) { if (args[i] == "--dir") dir = args[i + 1]; }
        for (int i = 0; i < args.Length - 1; i++) {
            if (args[i] == "--pattern") File.Copy(Path.Combine(assets, args[i + 1]), Path.Combine(dir, args[i + 1]));
        }
        return 0;
    }
}
'@
$env:FAKEGH_LOG = Join-Path $testRoot 'gh-calls.log'
$env:FAKEGH_ASSETS = $assets

# Release v9.9.9 with a real zip (missing the required files, so the updater stops before installing).
$zipName = 'OneDriveSyncMonitor-Setup-v9.9.9.zip'
$zipSource = Join-Path $testRoot 'zip-source'
New-Item -ItemType Directory -Path $zipSource -Force | Out-Null
Set-Content -LiteralPath (Join-Path $zipSource 'readme.txt') -Value 'not a real release' -Encoding ASCII
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($zipSource, (Join-Path $assets $zipName))
$zipHash = (Get-FileHash -LiteralPath (Join-Path $assets $zipName) -Algorithm SHA256).Hash.ToLowerInvariant()
$releaseUrl = 'https://github.com/btduy13/onedrive-sync-monitor/releases/download/v9.9.9/'
Set-Content -LiteralPath (Join-Path $assets 'release.json') -Encoding ASCII -Value (@{ tagName = 'v9.9.9'; assets = @(
    @{ name = $zipName; url = $releaseUrl + $zipName }, @{ name = "$zipName.sha256"; url = $releaseUrl + "$zipName.sha256" }) } | ConvertTo-Json -Depth 4)
function Set-PublishedChecksum([string]$Hash) { Set-Content -LiteralPath (Join-Path $assets "$zipName.sha256") -Value "$Hash  $zipName" -Encoding ASCII }

$logPath = Join-Path $data 'monitor.log'
. (Join-Path $install 'OneDriveSyncMonitor.ps1') -LoadFunctionsOnly -ConfigPath (Join-Path $data 'config.json') -LogPath $logPath `
    -StatePath (Join-Path $data 'state.json') -CloudStatePath (Join-Path $data 'cloud-backup-state.json')
$script:GhTimeoutSeconds = 3
$config = [pscustomobject]@{ AutoUpdateEnabled = $true; Repository = 'btduy13/onedrive-sync-monitor'; UpdateCheckHours = 24 }

# Runs one update check with gh resolved to the fake exe and every network and launch call stubbed.
function Invoke-Case([string]$Mode, [bool]$Signed) {
    $env:FAKEGH_MODE = $Mode
    foreach ($file in @($logPath, $env:FAKEGH_LOG)) { if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force } }
    $script:LastUpdateCheckUtc = [DateTime]::MinValue
    $script:Launch = $null
    $script:HttpsCalls = 0
    function Get-Command { [pscustomobject]@{ Source = $fakeGh } }
    if ($Signed) {
        function Get-AuthenticodeSignature { param($LiteralPath)
            [pscustomobject]@{ Status = 'Valid'; SignerCertificate = [pscustomobject]@{ Subject = 'CN="GitHub, Inc.", O="GitHub, Inc.", L=San Francisco, S=California, C=US' } } }
    }
    function Invoke-RestMethod { $script:HttpsCalls++
        [pscustomobject]@{ tag_name = 'v9.9.9'; assets = @(
            [pscustomobject]@{ name = $zipName; browser_download_url = $releaseUrl + $zipName },
            [pscustomobject]@{ name = "$zipName.sha256"; browser_download_url = $releaseUrl + "$zipName.sha256" }) } }
    function Invoke-WebRequest { $script:HttpsCalls++; [pscustomobject]@{ Content = "$zipHash  $zipName" } }
    function Start-Process { param($FilePath, $ArgumentList, $WindowStyle) $script:Launch = $ArgumentList }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $result = Invoke-SelfUpdateCheck -Config $config
    [pscustomobject]@{
        Result = $result; Seconds = $watch.Elapsed.TotalSeconds; Launch = $script:Launch; HttpsCalls = $script:HttpsCalls
        Log = [string](Get-Content -LiteralPath $logPath -Raw)
        GhCalls = $(if (Test-Path -LiteralPath $env:FAKEGH_LOG) { [string](Get-Content -LiteralPath $env:FAKEGH_LOG -Raw) } else { '' })
    }
}

# Runs the real updater (as the monitor would launch it, minus the wait on the monitor process).
function Invoke-Updater([string]$Arguments) {
    $updaterLog = Join-Path $install 'monitor.log'
    if (Test-Path -LiteralPath $updaterLog) { Remove-Item -LiteralPath $updaterLog -Force }
    $process = Microsoft.PowerShell.Management\Start-Process -FilePath (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe') `
        -ArgumentList ($Arguments -replace '-MonitorPid \d+', '-MonitorPid 0') -WindowStyle Hidden -Wait -PassThru
    [string](Get-Content -LiteralPath $updaterLog -Raw)
}
function Get-StageFolders { @(Get-ChildItem -LiteralPath $install -Directory -Force -Filter '.OneDriveSyncMonitor-update-*') }

try {
    # 1. gh signed and signed in: lookup and download go through gh; the updater gets the local zip and verifies it.
    Set-PublishedChecksum $zipHash
    $case = Invoke-Case -Mode 'ok' -Signed $true
    Assert ($case.Result -eq $true) "gh ok: update not started. Log: $($case.Log)"
    Assert ($case.Log -match 'INFO update check via gh' -and $case.Log -notmatch 'via https|WARN') "gh ok: wrong channel log: $($case.Log)"
    Assert ($case.HttpsCalls -eq 0) 'gh ok: https was called.'
    Assert ($case.GhCalls -match "(?m)^release\|download\|v9\.9\.9\|--repo\|btduy13/onedrive-sync-monitor\|--pattern\|$([regex]::Escape($zipName))\|--pattern\|$([regex]::Escape("$zipName.sha256"))\|--dir\|") "gh ok: download args: $($case.GhCalls)"
    Assert (@($case.GhCalls.Trim() -split "`r?`n" | Where-Object { $_ -notmatch ' prompt=1 notifier=1$' }).Count -eq 0) "gh ok: no-prompt variables missing: $($case.GhCalls)"
    $packageMatch = [regex]::Match($case.Launch, '-PackagePath "(?<path>[^"]+)"')
    Assert ($packageMatch.Success -and $case.Launch -notmatch '-DownloadUrl' -and $case.Launch -match "-ExpectedSha256 $zipHash ") "gh ok: launch args: $($case.Launch)"
    $stage = Split-Path -Parent $packageMatch.Groups['path'].Value
    Assert ((Split-Path -Parent $stage) -eq $install -and (Test-Path -LiteralPath $packageMatch.Groups['path'].Value -PathType Leaf)) "gh ok: package not staged in the install: $($packageMatch.Groups['path'].Value)"
    $updaterLog = Invoke-Updater $case.Launch
    Assert ($updaterLog -match 'Release is missing required file' -and $updaterLog -notmatch 'checksum mismatch') "gh ok: updater did not accept the verified local package: $updaterLog"
    Assert ((Get-StageFolders).Count -eq 0) 'gh ok: updater left the staging folder.'

    # 2. Checksum published by the release does not match the zip gh downloaded: the updater rejects it.
    Set-PublishedChecksum ('0' * 64)
    $case = Invoke-Case -Mode 'ok' -Signed $true
    Assert ($case.Result -eq $true -and $case.Launch -match '-PackagePath "') "mismatch: update not handed to the updater: $($case.Log)"
    $updaterLog = Invoke-Updater $case.Launch
    Assert ($updaterLog -match 'Release checksum mismatch' -and $updaterLog -notmatch 'missing required file') "mismatch: not rejected: $updaterLog"
    Assert ((Get-StageFolders).Count -eq 0) 'mismatch: updater left the staging folder.'
    Set-PublishedChecksum $zipHash

    # 3. gh not signed in: one WARN with the reason, then the https path in the same check.
    $case = Invoke-Case -Mode 'signedout' -Signed $true
    Assert ($case.Result -eq $true -and $case.HttpsCalls -eq 2) "signed out: https not used. Log: $($case.Log)"
    Assert (([regex]::Matches($case.Log, 'WARN')).Count -eq 1 -and $case.Log -match 'WARN update via gh unavailable.*not signed in.*not logged into') "signed out: WARN: $($case.Log)"
    Assert ($case.Log -match 'INFO update check via https' -and $case.Log -notmatch 'check via gh') "signed out: channel log: $($case.Log)"
    Assert ($case.Launch -match "-DownloadUrl `"$([regex]::Escape($releaseUrl + $zipName))`"" -and $case.Launch -notmatch '-PackagePath') "signed out: launch args: $($case.Launch)"
    Assert ($case.GhCalls -notmatch 'release') 'signed out: gh release was called.'

    # 4. gh hangs on the release lookup: killed at the timeout, then the https path.
    $case = Invoke-Case -Mode 'hang' -Signed $true
    Assert ($case.Result -eq $true -and $case.HttpsCalls -eq 2 -and $case.Launch -match '-DownloadUrl ') "hang: no https fallback. Log: $($case.Log)"
    Assert ($case.Log -match 'WARN update via gh failed; using https: gh release view timed out after 3 s' -and ([regex]::Matches($case.Log, 'WARN')).Count -eq 1) "hang: WARN: $($case.Log)"
    Assert ($case.Seconds -lt 20) "hang: check took $($case.Seconds) s."
    Assert (@(Get-Process -Name gh -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $fakeGh }).Count -eq 0) 'hang: fake gh still running after the timeout.'

    # 5. gh.exe without a valid GitHub signature (the real check, on the unsigned fake) is never run.
    $case = Invoke-Case -Mode 'ok' -Signed $false
    Assert ($case.Result -eq $true -and $case.HttpsCalls -eq 2) "unsigned: https not used. Log: $($case.Log)"
    Assert ($case.Log -match 'WARN update via gh unavailable; using https: gh is not signed by GitHub') "unsigned: WARN: $($case.Log)"
    Assert ($case.GhCalls -eq '') "unsigned: fake gh was run: $($case.GhCalls)"

    # 6. The updater refuses a local package outside a staging folder of the install, and leaves it alone.
    $outside = Join-Path $testRoot $zipName
    Copy-Item -LiteralPath (Join-Path $assets $zipName) -Destination $outside
    $fakeStage = Join-Path $install '.OneDriveSyncMonitor-update-not-a-guid'
    New-Item -ItemType Directory -Path $fakeStage -Force | Out-Null
    Copy-Item -LiteralPath $outside -Destination $fakeStage
    foreach ($package in @($outside, (Join-Path $fakeStage $zipName), (Join-Path $install "x\..\..\$zipName"))) {
        $updaterLog = Invoke-Updater ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Repository "btduy13/onedrive-sync-monitor" -ReleaseTag "v9.9.9" -PackagePath "{1}" -ExpectedSha256 {2} -InstallPath "{3}" -MonitorPid 0' -f `
            (Join-Path $install 'Update-OneDriveSyncMonitor.ps1'), $package, $zipHash, $install)
        Assert ($updaterLog -match 'update failed: Refusing release package outside the update staging folder' -and $updaterLog -notmatch 'checksum') "outside ${package}: not refused: $updaterLog"
    }
    Assert ((Test-Path -LiteralPath $outside) -and (Test-Path -LiteralPath (Join-Path $fakeStage $zipName))) 'outside: refused package was deleted.'
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item Env:\FAKEGH_MODE, Env:\FAKEGH_LOG, Env:\FAKEGH_ASSETS -ErrorAction SilentlyContinue
}
'PASS: 6 gh update scenarios (gh download and checksum, mismatch, signed out, hang, unsigned, outside package; GitHub not contacted).'
