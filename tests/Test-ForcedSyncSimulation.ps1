param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot), [string[]]$Only = @())
# End-to-end simulation of the 1.8.0 daily forced sync on the file server PC01. The real monitor
# (OneDriveSyncMonitor.ps1), the real supervisor loop (Invoke-LibrarySupervisor) and the real
# cloud engine (OneDriveCloudBackup.ps1) run together on one injected clock. Stubbed at the
# edges only: Microsoft Graph (an in-memory drive behind Invoke-MgGraphRequest), the OneDrive
# client (sync state and process), GitHub releases, the webhook, the HKCU Run key and process
# starts. Each scenario is one night; checks marked [PRODUCT BUG] fail because the product
# breaks PLAN-1.8.0.md, not because of the test.
#
# Clock notes. Get-LibraryUtcNow and every monitor -NowUtc read the simulated clock. The forced
# sync heartbeat thread uses the wall clock, so its writer is replaced by one that stamps the
# simulated time at the same moments (every publish and every 20 simulated seconds). Values the
# product writes with the wall clock (status.json CheckedUtc, the final record HeartbeatUtc, the
# operator pause time) lie in the future of the simulated night, so they always look fresh.
#
# Product bugs the checks tagged [PRODUCT BUG Bn] catch (they fail until the product is fixed):
#   B1  A supervisor process that started before 05:00 runs the day's forced sync at any hour
#       (machine asleep until 08:30), instead of recording it missed (Get-LibraryForcedSyncAction).
#   B2  The IT report leaves out CloudNotApplied, Failed and NotAppliedPaths (Invoke-ForcedSyncReport).
#   B3  An update whose installer check passes just before 05:00 pauses the run that starts at
#       05:00; the day's run ends Incomplete and is never run again that day.
#
# The whole file takes about 25 minutes; -Only 1,2a,7 runs the scenarios whose names start so.
$ErrorActionPreference = 'Stop'
$script:RepoRoot = (Resolve-Path -LiteralPath $SourceRoot).Path
$script:OnlyScenarios = @($Only | ForEach-Object { $_ -split "," } | Where-Object { $_ })

# ---- Isolation: nothing below may reach the real install, the network, the registry or a process ----
$realLocalAppData = [Environment]::GetFolderPath('LocalApplicationData')
$realMonitorFolder = Join-Path $realLocalAppData 'OneDriveSyncMonitor'
$runKeyPath = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$realRunBefore = Get-ItemProperty -Path $runKeyPath -ErrorAction SilentlyContinue | Select-Object OneDriveMultiLibrarySync, OneDriveSyncMonitor, OneDriveCloudBackup | ConvertTo-Json -Compress
$simRoot = Join-Path ([IO.Path]::GetTempPath()) ('OdsmSim-' + [guid]::NewGuid().ToString('N'))
$env:LOCALAPPDATA = Join-Path $simRoot 'localappdata'
$simApp = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor'
$simLib = Join-Path $simApp 'libraries'
if (-not $env:LOCALAPPDATA.StartsWith([IO.Path]::GetTempPath(), [StringComparison]::OrdinalIgnoreCase) -or
    $simApp -ieq $realMonitorFolder -or $simApp.StartsWith($realMonitorFolder, [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Refusing to run: LOCALAPPDATA does not point into a temporary folder.'
}
New-Item -ItemType Directory -Force -Path $simLib | Out-Null
$programFiles = @('OneDriveSyncMonitor.ps1', 'MultiLibrarySync.ps1', 'OneDriveCloudBackup.ps1', 'Find-CompanyBackupSource.ps1',
    'Manage-OneDriveSyncMonitorUi.ps1', 'Manage-OneDriveSyncMonitorInstances.ps1', 'Update-OneDriveSyncMonitor.ps1')
foreach ($name in $programFiles) { Copy-Item -LiteralPath (Join-Path $script:RepoRoot $name) -Destination (Join-Path $simApp $name) }
[IO.File]::WriteAllText((Join-Path $simApp 'version.json'), '{ "name": "OneDrive Sync Monitor", "version": "1.8.0", "repository": "example/odsm" }')

$powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$global:OdsmSim = @{
    Root = $simRoot; App = $simApp; Lib = $simLib; Sources = (Join-Path $simRoot 'OneDrive - Example')
    LibraryRoot = (Join-Path (Join-Path $simRoot 'OneDrive - Example') 'Projects'); CloudStore = (Join-Path $simRoot 'cloud'); Snapshot = (Join-Path $simRoot 'snapshot')
    RunCommand = ('"' + $powershellExe + '" -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + (Join-Path $simApp 'MultiLibrarySync.ps1') + '" -DataRoot "' + $simLib + '"')
    MutexName = ('Local\OdsmSim-' + [guid]::NewGuid().ToString('N'))
    Now = [DateTime]::MinValue; Until = [DateTime]::MaxValue; InStep = $false
    Checks = (New-Object 'System.Collections.Generic.List[object]')
}

# Every edge the product could cross is a global function, so the monitor module, the supervisor
# and child scripts (the dashboard helper, MultiLibrarySync.ps1 -Enable/-Disable) all see it.
function global:Invoke-RestMethod {
    [CmdletBinding()] param($Uri, $Method, $ContentType, $Body, $TimeoutSec, $Headers)
    if ([string]$Uri -notlike 'https://example.invalid/*') { throw "test tried to contact $Uri" }
    $payload = [Text.Encoding]::UTF8.GetString([byte[]]$Body) | ConvertFrom-Json
    $global:OdsmSim.Sent.Add([pscustomobject]@{ AtUtc = $global:OdsmSim.Now; Reason = [string]$payload.reason; Subject = [string]$payload.subject
        Status = [string]$payload.status; Text = [string]$payload.text; HasSubject = ($null -ne $payload.PSObject.Properties['subject']) })
}
function global:Invoke-WebRequest { throw "test tried a web request: $args" }
function global:Invoke-MgGraphRequest {
    [CmdletBinding()] param([string]$Method, [string]$Uri, $Body, [string]$ContentType, $Headers, [string]$InputFilePath, [string]$OutputFilePath, [string]$OutputType)
    & $global:OdsmSim.Graph $Method $Uri $OutputFilePath
}
function global:Connect-MgGraph { throw 'test tried to sign in to Graph' }
function global:Get-MgContext { throw 'test tried to read the Graph context' }
function global:Get-ItemProperty {
    [CmdletBinding()] param([Parameter(Position = 0)]$Path, [Parameter(Position = 1)]$Name, $LiteralPath)
    if ([string]$Path -ne 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run') { return $null }
    $values = $global:OdsmSim.Run
    if ($Name) { if (-not $values.ContainsKey([string]$Name)) { return $null }; return [pscustomobject]@{ $Name = $values[[string]$Name] } }
    return [pscustomobject]$values
}
function global:Set-ItemProperty {
    [CmdletBinding()] param([Parameter(Position = 0)]$Path, [Parameter(Position = 1)]$Name, [Parameter(Position = 2)]$Value)
    if ([string]$Path -ne 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run') { throw "test tried to write registry $Path" }
    $global:OdsmSim.Run[[string]$Name] = [string]$Value
}
function global:Remove-ItemProperty {
    [CmdletBinding()] param([Parameter(Position = 0)]$Path, [Parameter(Position = 1)]$Name)
    if ([string]$Path -ne 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run') { throw "test tried to write registry $Path" }
    $global:OdsmSim.Run.Remove([string]$Name)
}
function global:New-ItemProperty { throw 'test tried to write registry' }
function global:Get-Process {
    [CmdletBinding()] param([Parameter(Position = 0)][string[]]$Name, [int[]]$Id)
    if ($Name) {
        if ($Name -notcontains 'OneDrive') { throw "test listed processes $Name" }
        if (-not $global:OdsmSim.OneDriveRunning) { return }
        $fake = [pscustomobject]@{ Name = 'OneDrive'; Id = 1; Responding = $true; SessionId = [Diagnostics.Process]::GetCurrentProcess().SessionId
            Path = 'C:\Simulated\OneDrive.exe'; StartTime = $global:OdsmSim.OneDriveStartedUtc.ToLocalTime() }
        $fake | Add-Member -MemberType ScriptMethod -Name Dispose -Value { }
        return $fake
    }
    if ($Id) { return Microsoft.PowerShell.Management\Get-Process -Id $Id -ErrorAction SilentlyContinue }
    throw 'test listed processes'
}
function global:Start-Process {
    [CmdletBinding()] param([Parameter(Position = 0)]$FilePath, [Parameter(Position = 1)]$ArgumentList, $WindowStyle, [switch]$PassThru, [switch]$Wait)
    $sim = $global:OdsmSim
    $text = @($ArgumentList) -join ' '
    $sync = Join-Path $sim.App 'MultiLibrarySync.ps1'
    if ([string]$FilePath -ine (Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe') -or $text -notlike ('*-File "' + $sync + '"*')) { throw "test tried to start $FilePath $text" }
    $enable = $text -match '\s-Enable(\s|$)'
    $sim.ProcessStarts.Add([pscustomobject]@{ AtUtc = $sim.Now; Enable = $enable; Arguments = $text })
    # MultiLibrarySync.ps1 -Enable runs here, in-process; it starts the supervisor through this stub again.
    if ($enable) { & $sync -Enable -DataRoot $sim.Lib; return }
    if (-not $sim.Sup.Alive) { $sim.Sup.StartRequested = $true }
}
foreach ($blocked in 'Stop-Process', 'Wait-Process', 'Register-ScheduledTask', 'Unregister-ScheduledTask', 'Start-ScheduledTask', 'Stop-ScheduledTask', 'Get-ScheduledTask', 'New-ScheduledTaskAction', 'Invoke-CimMethod', 'Start-Job') {
    Set-Item -Path ('function:global:' + $blocked) -Value ([scriptblock]::Create("throw 'test tried $blocked'"))
}
function global:Get-CimInstance { @() }
# Sleeping moves the simulated clock. The supervisor loop's pause between cycles is where a
# scenario may end (SIM-END) and where a killed supervisor finally unwinds (SIM-KILL).
function global:Start-Sleep {
    [CmdletBinding()] param([Parameter(Position = 0)][double]$Seconds = 0, [int]$Milliseconds = 0)
    $sim = $global:OdsmSim
    if ([string](Get-PSCallStack)[1].FunctionName -eq 'Invoke-LibrarySupervisor') {
        if ($sim.Sup.Dying) { throw 'SIM-KILL' }
        if ($sim.Now -ge $sim.Until) { throw 'SIM-END' }
    }
    & $sim.Step ($Seconds + $Milliseconds / 1000.0)
}

# ---- Load the real product from the simulated install folder ------------------------------------
. (Join-Path $simApp 'MultiLibrarySync.ps1') -LoadFunctionsOnly -DataRoot $simLib
if ($DataRoot -ne $simLib -or (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor') -ne $simApp) { throw 'Refusing to run: the supervisor did not load against the simulated data root.' }
[void](Get-LibraryCloudFilesState -Path $env:TEMP)   # load the native helper before it is stubbed
$global:OdsmSim.SaveJson = ${function:Save-LibraryJson}
$global:OdsmSim.Mon = New-Module -Name OdsmSimMonitor -ArgumentList (Join-Path $simApp 'OneDriveSyncMonitor.ps1') -ScriptBlock {
    param($MonitorScript)
    . $MonitorScript -LoadFunctionsOnly
    # The OneDrive client, gh and GitHub: stubbed. Everything else is the real monitor.
    function script:Get-OneDriveAccounts { @() }
    function script:Get-GhCliPath { throw 'gh is not installed' }
    function script:Invoke-GhCli { throw 'test tried gh' }
    function script:Get-LatestReleaseInfo { param($Repository, $GhPath) $global:OdsmSim.ReleaseLookups.Add($global:OdsmSim.Now); [pscustomobject]@{ tag_name = $global:OdsmSim.LatestTag; assets = @() } }
    function script:Start-ReleaseUpdate { param($Release, $Repository, $ReleaseVersion, $PackageVariant, $GhPath)
        $global:OdsmSim.Installs.Add([pscustomobject]@{ AtUtc = $global:OdsmSim.Now; Version = [string]$ReleaseVersion; Variant = [string]$PackageVariant }); $true }
    function script:Invoke-SafeOneDriveRecovery { param($Result, $Config, $ForcedSyncWindow) $global:OdsmSim.OneDriveRecoveries++ }
    function script:Invoke-OneDriveStallRecovery { param($Result, $Config) }
    Export-ModuleMember -Function @()
}
$global:OdsmSim.Updater = New-Module -Name OdsmSimUpdater -ArgumentList (Join-Path $simApp 'Update-OneDriveSyncMonitor.ps1'), $simApp -ScriptBlock {
    param($UpdaterScript, $InstallFolder)
    . $UpdaterScript -LoadFunctionsOnly -Repository 'example/odsm' -ReleaseTag 'v1.8.1' -ExpectedSha256 ('0' * 64) -InstallPath $InstallFolder `
        -PackagePath (Join-Path $InstallFolder '.OneDriveSyncMonitor-update-0123456789abcdef0123456789abcdef\release.zip')
    Export-ModuleMember -Function @()
}
$global:OdsmSim.Instances = New-Module -Name OdsmSimInstances -ArgumentList (Join-Path $simApp 'Manage-OneDriveSyncMonitorInstances.ps1') -ScriptBlock {
    param($InstancesScript)
    . $InstancesScript
    # No real process or scheduled task is listed or stopped.
    function script:Get-OwnedScriptProcesses { @() }
    function script:Get-OwnedMonitorTask { $null }
    function script:Get-OwnedTrayProcesses { @() }
    Export-ModuleMember -Function @()
}

# Supervisor edges: the clock, the OneDrive client and the library mapping.
function Get-LibraryUtcNow { return $global:OdsmSim.Now }
function Get-LibraryOneDriveStartedUtc { if ($global:OdsmSim.OneDriveRunning) { return $global:OdsmSim.OneDriveStartedUtc }; return $null }
function Get-SyncMappings { param($Evidence) return @($global:OdsmSim.Mapping) }
function Clear-LibraryMemory { }   # three full garbage collections per cycle: a quarter of the run time, no behaviour
function Register-LibraryWatchers { param($Mappings, $Watchers) }
function Add-LibraryFileEvents { param($Root, $Watchers) }
function Resolve-SyncLibrary {
    param($Mapping)
    if ($global:OdsmSim.Sup.Dying) { throw 'SIM-KILL' }
    return [pscustomobject]@{ TargetType = 'SharePoint'; AuthMode = 'Delegated'; Account = $Mapping.Account; TenantId = $Mapping.TenantId; SourceRoot = $Mapping.SourceRoot
        LibraryWebUrl = $Mapping.LibraryWebUrl; SyncMode = 'BidirectionalRepair'; DriveId = $global:OdsmSim.Cloud.DriveId; SiteId = 'site-pc01' }
}
function Get-LibraryCloudFilesState {
    param([string]$Path)
    if ($global:OdsmSim.Sup.Dying) { throw 'SIM-KILL' }
    $root = $global:OdsmSim.LibraryRoot + '\'
    $relative = if ($Path.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $Path.Substring($root.Length) } else { $Path }
    if ($global:OdsmSim.NotInSync.Contains($relative)) { return 0 }
    return 8
}
# The heartbeat thread, on the simulated clock: it writes what the run publishes, stamped now.
$script:RealPublishForced = ${function:Publish-LibraryForcedRecord}
function Start-LibraryForcedHeartbeat {
    param($Run, [string]$Root)
    $Run.Heartbeat = [hashtable]::Synchronized(@{ Active = $true; Record = $null; Seq = 0; Path = (Join-Path $Root 'forced-sync.json'); LastUtc = [DateTime]::MinValue })
    $global:OdsmSim.Hb = $Run.Heartbeat
    $global:OdsmSim.RunStarts.Add([pscustomobject]@{ AtUtc = $global:OdsmSim.Now; RunId = [string]$Run.Record.RunId; Stage = [string]$Run.Record.Stage })
    Publish-LibraryForcedRecord $Run
}
function Stop-LibraryForcedHeartbeat { param($Run) if ($Run.Heartbeat) { $Run.Heartbeat.Active = $false }; $global:OdsmSim.Hb = $null }
function Publish-LibraryForcedRecord { param($Run) & $script:RealPublishForced $Run; Write-SimHeartbeat }
function Write-SimHeartbeat {
    $sim = $global:OdsmSim; $beat = $sim.Hb
    if ($null -eq $beat -or -not $beat.Active -or $null -eq $beat.Record -or $sim.Sup.Dying) { return }
    $copy = [ordered]@{}
    foreach ($key in $beat.Record.Keys) { $copy[$key] = $beat.Record[$key] }
    $copy.HeartbeatUtc = $sim.Now.ToString('o')
    & $sim.SaveJson -Value $copy -Path $beat.Path -Stream
    $beat.LastUtc = $sim.Now
}

# ---- The simulated cloud: one SharePoint drive behind Invoke-MgGraphRequest ------------------------
function New-SimGraphError([int]$Status, [string]$Message) {
    $exception = [Exception]::new("simulated Graph HTTP $Status`: $Message")
    $exception | Add-Member -NotePropertyName ResponseStatusCode -NotePropertyValue $Status
    return $exception
}
function Get-SimCloudPath($Item) {
    $cloud = $global:OdsmSim.Cloud; $names = New-Object 'System.Collections.Generic.List[string]'
    for ($node = $Item; $node -and -not $node.IsRoot; $node = $cloud.Items[$node.ParentId]) { $names.Insert(0, $node.Name) }
    return ($names -join '\')
}
function Add-SimCloudItem([string]$Name, [string]$ParentId, [bool]$IsFolder) {
    $cloud = $global:OdsmSim.Cloud; $cloud.Next++
    $item = @{ Id = ('item-' + $cloud.Next); Name = $Name; ParentId = $ParentId; IsFolder = $IsFolder; IsRoot = $false; Version = 1; Size = 0; Modified = $global:OdsmSim.Now; QuickXor = ''; Blob = ''; Deleted = $false }
    $cloud.Items[$item.Id] = $item
    return $item
}
function Get-SimCloudFolder([string]$Path) {
    $cloud = $global:OdsmSim.Cloud
    if (-not $Path) { return $cloud.Items[$cloud.RootId] }
    if ($cloud.ByPath.ContainsKey($Path)) { return $cloud.Items[$cloud.ByPath[$Path]] }
    $cut = $Path.LastIndexOf('\')
    $parent = Get-SimCloudFolder $(if ($cut -gt 0) { $Path.Substring(0, $cut) } else { '' })
    $folder = Add-SimCloudItem -Name $Path.Substring($cut + 1) -ParentId $parent.Id -IsFolder $true
    $cloud.ByPath[$Path] = $folder.Id; $cloud.Log.Add($folder.Id)
    return $folder
}
function Set-SimCloudFile([string]$Path, [string]$Text) {
    # Creates or changes a cloud file (an engineer working in SharePoint).
    $sim = $global:OdsmSim; $cloud = $sim.Cloud
    if ($cloud.ByPath.ContainsKey($Path)) { $item = $cloud.Items[$cloud.ByPath[$Path]]; $item.Version++ }
    else {
        $cut = $Path.LastIndexOf('\')
        $parent = Get-SimCloudFolder $(if ($cut -gt 0) { $Path.Substring(0, $cut) } else { '' })
        $item = Add-SimCloudItem -Name $Path.Substring($cut + 1) -ParentId $parent.Id -IsFolder $false
        $item.Blob = Join-Path $sim.CloudStore ($item.Id + '.bin'); $cloud.ByPath[$Path] = $item.Id
    }
    [IO.File]::WriteAllText($item.Blob, $Text)
    $item.Size = (New-Object IO.FileInfo $item.Blob).Length; $item.QuickXor = Get-CloudQuickXorHash -LiteralPath $item.Blob; $item.Modified = $sim.Now
    $cloud.Log.Add($item.Id)
    return $item
}
function Remove-SimCloudFile([string]$Path) {
    $cloud = $global:OdsmSim.Cloud; $item = $cloud.Items[$cloud.ByPath[$Path]]
    $item.Deleted = $true; $item.Version++; $cloud.ByPath.Remove($Path); $cloud.Log.Add($item.Id)
}
function Rename-SimCloudFile([string]$From, [string]$To) {
    $cloud = $global:OdsmSim.Cloud; $item = $cloud.Items[$cloud.ByPath[$From]]
    $cloud.ByPath.Remove($From); $item.Name = $To.Substring($To.LastIndexOf('\') + 1); $item.Version++; $item.Modified = $global:OdsmSim.Now
    $cloud.ByPath[$To] = $item.Id; $cloud.Log.Add($item.Id)
}
function ConvertTo-SimGraphItem($Item, [switch]$Delta) {
    $drive = $global:OdsmSim.Cloud.DriveId
    $graph = [ordered]@{ id = $Item.Id; name = $Item.Name }
    if ($Item.IsRoot) { $graph.root = [pscustomobject]@{}; $graph.folder = [pscustomobject]@{ childCount = 0 }; return [pscustomobject]$graph }
    $graph.eTag = '"{' + $Item.Id + '},' + $Item.Version + '"'
    $graph.size = [long]$Item.Size
    $parent = [ordered]@{ driveId = $drive; id = $Item.ParentId }
    # Like Graph: path lookups name the parent folder's path, delta items do not.
    if (-not $Delta) {
        $parentPath = Get-SimCloudPath $global:OdsmSim.Cloud.Items[$Item.ParentId]
        $parent.path = '/drives/' + $drive + '/root:' + $(if ($parentPath) { '/' + $parentPath.Replace('\', '/') } else { '' })
    }
    $graph.parentReference = [pscustomobject]$parent
    $graph.lastModifiedDateTime = $Item.Modified.ToString('o')
    $graph.fileSystemInfo = [pscustomobject]@{ lastModifiedDateTime = $Item.Modified.ToString('o') }
    if ($Item.Deleted) { $graph.deleted = [pscustomobject]@{ state = 'deleted' } }
    if ($Item.IsFolder) { $graph.folder = [pscustomobject]@{ childCount = 0 } }
    elseif (-not $Item.Deleted) { $graph.file = [pscustomobject]@{ mimeType = 'application/octet-stream'; hashes = [pscustomobject]@{ quickXorHash = $Item.QuickXor } } }
    return [pscustomobject]$graph
}
function Invoke-SimGraph([string]$Method, [string]$Uri, [string]$OutputFilePath) {
    $sim = $global:OdsmSim; $cloud = $sim.Cloud
    if ($sim.Sup.Dying) { throw 'SIM-KILL' }
    $prefix = 'https://graph.microsoft.com/v1.0/drives/' + $cloud.DriveId + '/'
    if (-not $Uri.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { $sim.UnknownGraph.Add("$Method $Uri"); throw (New-SimGraphError 400 "unknown request $Uri") }
    $rest = $Uri.Substring($prefix.Length); $query = ''
    $mark = $rest.IndexOf('?'); if ($mark -ge 0) { $query = $rest.Substring($mark + 1); $rest = $rest.Substring(0, $mark) }
    $kind = ''; $item = $null; $relative = ''; $childName = ''
    if ($rest -eq 'root') { $kind = 'Item'; $item = $cloud.Items[$cloud.RootId] }
    elseif ($rest -eq 'root/delta') { $kind = 'Delta' }
    elseif ($rest.StartsWith('root:/')) {
        $kind = 'Path'
        $relative = (@($rest.Substring(6).TrimEnd(':').Split('/') | ForEach-Object { [Uri]::UnescapeDataString($_) }) -join '\')
        if ($cloud.ByPath.ContainsKey($relative)) { $item = $cloud.Items[$cloud.ByPath[$relative]] }
    }
    elseif ($rest -match '^items/([^/:]+)(.*)$') {
        $item = $cloud.Items[[Uri]::UnescapeDataString($Matches[1])]; $tail = $Matches[2]
        if ($null -ne $item -and $item.Deleted) { $item = $null }
        if ($tail -eq '') { $kind = 'Item' } elseif ($tail -eq '/children') { $kind = 'Children' } elseif ($tail -eq '/content') { $kind = 'Content' }
        elseif ($tail.StartsWith(':/')) { $kind = 'Child'; $childName = [Uri]::UnescapeDataString($tail.Substring(2).TrimEnd(':')) }
        if ($null -ne $item) { $relative = Get-SimCloudPath $item }
    }
    if (-not $kind) { $sim.UnknownGraph.Add("$Method $Uri"); throw (New-SimGraphError 400 "unknown request $Uri") }
    if ($kind -eq 'Child' -and $null -ne $item) { $relative = if ($relative) { $relative + '\' + $childName } else { $childName } }
    $forced = ($null -ne $sim.Hb -and $sim.Hb.Active)
    $sim.GraphLog.Add([pscustomobject]@{ AtUtc = $sim.Now; Method = $Method; Kind = $kind; Path = $relative; Forced = $forced })
    if ($Method -ne 'GET') {
        $sim.CloudWrites.Add([pscustomobject]@{ AtUtc = $sim.Now; Method = $Method; Uri = $Uri; Path = $relative })
        throw (New-SimGraphError 403 'the simulation refuses every cloud write')
    }
    if ($null -ne $sim.GraphHook) { & $sim.GraphHook $kind $relative }
    # The request is in flight: time passes (the monitor, the heartbeat and scripted events run).
    $latency = 1
    foreach ($slow in $sim.SlowPrefixes.Keys) { if ($relative -like ($slow + '*')) { $latency = $sim.SlowPrefixes[$slow] } }
    Step-SimTime $latency
    switch ($kind) {
        'Delta' {
            $from = if ($query -match '(^|&)token=(\d+)') { [int]$Matches[2] } else { 0 }
            $to = [Math]::Min($cloud.Log.Count, $from + 100)
            $seen = @{}; $values = New-Object 'System.Collections.Generic.List[object]'
            for ($i = $from; $i -lt $to; $i++) { $id = $cloud.Log[$i]; if (-not $seen.ContainsKey($id)) { $seen[$id] = $true; $values.Add((ConvertTo-SimGraphItem $cloud.Items[$id] -Delta)) } }
            $page = [ordered]@{ value = $values.ToArray() }
            $link = $prefix + 'root/delta?token='
            if ($to -lt $cloud.Log.Count) { $page['@odata.nextLink'] = $link + $to } else { $page['@odata.deltaLink'] = $link + $to }
            return [pscustomobject]$page
        }
        'Children' {
            if ($null -eq $item) { throw (New-SimGraphError 404 'itemNotFound') }
            return [pscustomobject]@{ value = @($cloud.Items.Values | Where-Object { $_.ParentId -eq $item.Id -and -not $_.Deleted -and -not $_.IsRoot } | ForEach-Object { ConvertTo-SimGraphItem $_ }) }
        }
        'Content' {
            if ($null -eq $item -or $item.IsFolder) { throw (New-SimGraphError 404 'itemNotFound') }
            Copy-Item -LiteralPath $item.Blob -Destination $OutputFilePath -Force
            return $null
        }
        'Child' {
            $child = @($cloud.Items.Values | Where-Object { $null -ne $item -and $_.ParentId -eq $item.Id -and -not $_.Deleted -and $_.Name -ieq $childName }) | Select-Object -First 1
            if ($null -eq $child) { throw (New-SimGraphError 404 'itemNotFound') }
            return (ConvertTo-SimGraphItem $child)
        }
        default {
            if ($null -eq $item -or $item.Deleted) { throw (New-SimGraphError 404 'itemNotFound') }
            return (ConvertTo-SimGraphItem $item)
        }
    }
}
$global:OdsmSim.Graph = ${function:Invoke-SimGraph}

# ---- The OneDrive client's local side -----------------------------------------------------------
function Get-SimLocalPath([string]$Relative) { return (Join-Path $global:OdsmSim.LibraryRoot $Relative) }
function Set-SimLocalFile([string]$Relative, [string]$Text, [DateTime]$ModifiedUtc = $global:OdsmSim.Now) {
    $path = Get-SimLocalPath $Relative
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $path))
    [IO.File]::WriteAllText($path, $Text)
    [IO.File]::SetCreationTimeUtc($path, $ModifiedUtc); [IO.File]::SetLastWriteTimeUtc($path, $ModifiedUtc)
}
function Sync-SimDown([string]$Relative) {
    # OneDrive applies a cloud change: the local file gets the cloud content and modified time.
    $cloud = $global:OdsmSim.Cloud; $item = $cloud.Items[$cloud.ByPath[$Relative]]
    Set-SimLocalFile $Relative ([IO.File]::ReadAllText($item.Blob)) $item.Modified
}

# ---- Simulated processes and the clock ----------------------------------------------------------
function ConvertFrom-SimVietnam([string]$Text) {
    $format = if ($Text.Length -gt 16) { 'yyyy-MM-dd HH:mm:ss' } else { 'yyyy-MM-dd HH:mm' }
    return [DateTime]::SpecifyKind([DateTime]::ParseExact($Text, $format, [Globalization.CultureInfo]::InvariantCulture).AddHours(-7), 'Utc')
}
function Format-SimVietnam($Utc) { if ($null -eq $Utc) { return '(none)' }; return $Utc.AddHours(7).ToString('yyyy-MM-dd HH:mm:ss') + ' VN' }
function Add-SimEvent([string]$Vietnam, [string]$Name, [scriptblock]$Do) { $global:OdsmSim.Events.Add([pscustomobject]@{ At = (ConvertFrom-SimVietnam $Vietnam); Name = $Name; Do = $Do; Done = $false }) }
function Add-SimEventAfter([double]$Seconds, [string]$Name, [scriptblock]$Do) { $global:OdsmSim.Events.Add([pscustomobject]@{ At = $global:OdsmSim.Now.AddSeconds($Seconds); Name = $Name; Do = $Do; Done = $false }) }

function Step-SimTime([double]$Seconds) {
    # Moves the clock forward. On the way: heartbeat writes every 20 s while a run is active,
    # scripted events at their time, and a monitor cycle every 60 s while the monitor runs.
    $sim = $global:OdsmSim
    if ($sim.Sup.Dying) { throw 'SIM-KILL' }
    $target = $sim.Now.AddSeconds([Math]::Max(0, $Seconds))
    if ($sim.InStep) { $sim.Now = $target; return }
    $sim.InStep = $true
    try {
        while ($true) {
            $next = $target
            if ($sim.Monitor.Alive -and $sim.Monitor.NextUtc -lt $next) { $next = $sim.Monitor.NextUtc }
            foreach ($event in $sim.Events) { if (-not $event.Done -and $event.At -lt $next) { $next = $event.At } }
            if ($null -ne $sim.Hb -and $sim.Hb.Active -and $sim.Hb.LastUtc.AddSeconds(20) -lt $next) { $next = $sim.Hb.LastUtc.AddSeconds(20) }
            if ($next -gt $sim.Now) { $sim.Now = $next }
            if ($null -ne $sim.Hb -and $sim.Hb.Active -and ($sim.Now - $sim.Hb.LastUtc).TotalSeconds -ge 20) { Write-SimHeartbeat }
            foreach ($event in @($sim.Events | Where-Object { -not $_.Done -and $_.At -le $sim.Now })) {
                $event.Done = $true
                $sim.EventLog.Add(('{0} {1}' -f (Format-SimVietnam $sim.Now), $event.Name))
                & $event.Do
            }
            if ($sim.Monitor.Alive -and $sim.Monitor.NextUtc -le $sim.Now) { $sim.Monitor.NextUtc = $sim.Now.AddSeconds(60); Invoke-SimMonitorCycle }
            if ($sim.Now -ge $target) { break }
        }
    }
    finally { $sim.InStep = $false }
}
$global:OdsmSim.Step = ${function:Step-SimTime}

function Invoke-SimMonitorCycle {
    # One pass of Invoke-MonitorLoop's body, with the simulated clock (its order is checked
    # against the real loop below).
    $sim = $global:OdsmSim
    $sim.Monitor.Cycles++; $watch = [Diagnostics.Stopwatch]::StartNew()
    try {
        & $sim.Mon {
            param($NowUtc, $MutexName)
            $check = @(Invoke-OneDriveCheck -NowUtc $NowUtc 6>$null | Where-Object { $_ -and $_.PSObject.Properties['Issues'] }) | Select-Object -Last 1
            $currentConfig = Get-MonitorConfig
            Invoke-SafeOneDriveRecovery -Result $check -Config $currentConfig -ForcedSyncWindow (Test-ForcedSyncWindow -Config $currentConfig -NowUtc $NowUtc)
            Invoke-OneDriveStallRecovery -Result $check -Config $currentConfig
            Invoke-SafeMultiLibraryRecovery -Config $currentConfig -NowUtc $NowUtc -MutexName $MutexName
            Invoke-PausedSyncRecovery
            Invoke-ForcedSyncReport -Config $currentConfig -NowUtc $NowUtc
            $global:OdsmSim.Monitor.Handover = [bool](Invoke-UpdatePolicy -Config $currentConfig -NowUtc $NowUtc)
        } $sim.Now $sim.MutexName | Out-Null
    }
    catch {
        if ((Get-SimSignal $_) -eq 'SIM-KILL') { throw }
        $sim.MonitorErrors.Add(('{0}: {1}' -f (Format-SimVietnam $sim.Now), $_.Exception.Message))
    }
    $sim.MonitorMs += $watch.ElapsedMilliseconds
    if ($sim.Monitor.Handover) {
        # The monitor exits to hand over to the updater.
        $sim.Monitor.Handover = $false; $sim.Monitor.Alive = $false
        & $sim.OnHandover
    }
}
function Start-SimMonitor([string]$Version = '') {
    $sim = $global:OdsmSim
    $sim.Monitor.Alive = $true; $sim.Monitor.NextUtc = $sim.Now; $sim.Monitor.Starts++
    & $sim.Mon { param($Version) $script:UpdateStartPending = $true; $script:LastGoodConfig = $null; if ($Version) { $script:MonitorVersion = $Version } } $Version
}
function Get-SimSignal($ErrorRecord) {
    for ($exception = $ErrorRecord.Exception; $null -ne $exception; $exception = $exception.InnerException) {
        if ($exception.Message -match 'SIM-(END|KILL)') { return 'SIM-' + $Matches[1] }
    }
    return ''
}
function Start-SimMutexHolder {
    # The supervisor holds its mutex for its whole life; another thread holds it here, so the
    # monitor's restart probe sees a live supervisor exactly while one runs.
    $flag = [hashtable]::Synchronized(@{ Held = $false; Release = $false })
    $shell = [powershell]::Create()
    [void]$shell.AddScript({
        param($Name, $Flag)
        $mutex = New-Object Threading.Mutex($false, $Name)
        [void]$mutex.WaitOne(); $Flag.Held = $true
        while (-not $Flag.Release) { [Threading.Thread]::Sleep(10) }
        $mutex.ReleaseMutex(); $mutex.Dispose()
    }).AddArgument($global:OdsmSim.MutexName).AddArgument($flag)
    $handle = $shell.BeginInvoke()
    for ($i = 0; $i -lt 500 -and -not $flag.Held; $i++) { [Threading.Thread]::Sleep(10) }
    if (-not $flag.Held) { throw 'the simulated supervisor could not take its mutex' }
    return @{ Shell = $shell; Handle = $handle; Flag = $flag }
}
function Stop-SimSupervisorProcess([string]$Why) {
    $sup = $global:OdsmSim.Sup
    if ($sup.Mutex) { $sup.Mutex.Flag.Release = $true; [void]$sup.Mutex.Shell.EndInvoke($sup.Mutex.Handle); $sup.Mutex.Shell.Dispose(); $sup.Mutex = $null }
    $sup.Alive = $false; $sup.Exits.Add([pscustomobject]@{ AtUtc = $global:OdsmSim.Now; Why = $Why })
    $global:OdsmSim.Hb = $null
}
function Save-SimSnapshot {
    $sim = $global:OdsmSim
    if (Test-Path -LiteralPath $sim.Snapshot) { Remove-Item -LiteralPath $sim.Snapshot -Recurse -Force }
    New-Item -ItemType Directory -Path $sim.Snapshot -Force | Out-Null
    Copy-Item -LiteralPath $sim.Lib -Destination (Join-Path $sim.Snapshot 'libraries') -Recurse
    Copy-Item -LiteralPath $sim.Sources -Destination (Join-Path $sim.Snapshot 'sources') -Recurse
}
function Restore-SimSnapshot {
    # A killed process writes nothing after its death: whatever unwinding wrote is undone.
    $sim = $global:OdsmSim
    foreach ($pair in @(@($sim.Lib, 'libraries'), @($sim.Sources, 'sources'))) {
        Remove-Item -LiteralPath $pair[0] -Recurse -Force
        Copy-Item -LiteralPath (Join-Path $sim.Snapshot $pair[1]) -Destination $pair[0] -Recurse
    }
}
function Stop-SimSupervisorKill {
    $sim = $global:OdsmSim; $sup = $sim.Sup
    if (-not $sup.Alive) { return }
    $sim.Kills.Add($sim.Now)
    if (-not $sup.Executing) { Stop-SimSupervisorProcess 'killed'; return }
    Save-SimSnapshot
    $sup.Dying = $true; $sim.Hb = $null
    throw 'SIM-KILL'
}
function Invoke-SimSupervisorProcess {
    $sim = $global:OdsmSim; $sup = $sim.Sup
    if (-not $sup.Alive) {
        # A new supervisor process: its start time, empty caches, its mutex.
        $sup.Alive = $true
        $sup.StartedUtc = if ($null -ne $sup.StartedOverride) { $sup.StartedOverride } else { $sim.Now }
        $sup.StartedOverride = $null
        $sup.Starts.Add($sim.Now)
        $script:LibraryProcessStartedUtc = $sup.StartedUtc
        $script:CloudFolderCaches = $null; $script:ForcedSyncDeadlineUtc = $null
        $script:LibraryThrottleStore.Clear()
        $sup.Mutex = Start-SimMutexHolder
    }
    $sup.StartRequested = $false; $sup.Executing = $true
    try {
        Invoke-LibrarySupervisor -Root $sim.Lib -Watchers @{} | Out-Null
        Stop-SimSupervisorProcess 'exited'
    }
    catch {
        $signal = Get-SimSignal $_
        if ($signal -eq 'SIM-KILL') { Restore-SimSnapshot; Stop-SimSupervisorProcess 'killed' }
        elseif ($signal -ne 'SIM-END') {
            $sim.SupervisorCrashes.Add(('{0}: {1}' -f (Format-SimVietnam $sim.Now), $_.Exception.Message))
            Stop-SimSupervisorProcess 'crashed'
        }
    }
    finally { $sup.Executing = $false; $sup.Dying = $false }
}
function Invoke-SimUntil([string]$Vietnam) {
    $sim = $global:OdsmSim; $until = ConvertFrom-SimVietnam $Vietnam; $sim.Until = $until
    for ($guard = 0; $guard -lt 200000; $guard++) {
        if ($sim.Sup.StartRequested -or ($sim.Sup.Alive -and $sim.Now -lt $until)) { Invoke-SimSupervisorProcess; continue }
        if ($sim.Now -ge $until) { return }
        $next = $until
        if ($sim.Monitor.Alive -and $sim.Monitor.NextUtc -lt $next) { $next = $sim.Monitor.NextUtc }
        foreach ($event in $sim.Events) { if (-not $event.Done -and $event.At -lt $next) { $next = $event.At } }
        Step-SimTime ($next - $sim.Now).TotalSeconds
    }
    throw 'the simulation did not advance'
}
function Stop-SimMachine {
    # Power off: OneDrive, the monitor and the supervisor all stop where they are.
    $sim = $global:OdsmSim
    $sim.OneDriveRunning = $false; $sim.Monitor.Alive = $false
    Stop-SimSupervisorKill
}
function Start-SimMachine {
    # Logon: OneDrive starts, the monitor task starts, the Run entry starts the supervisor.
    $sim = $global:OdsmSim
    $sim.OneDriveRunning = $true; $sim.OneDriveStartedUtc = $sim.Now
    Start-SimMonitor
    if ($sim.Run.ContainsKey('OneDriveMultiLibrarySync') -and -not $sim.Sup.Alive) { $sim.Sup.StartRequested = $true }
}
function Invoke-SimHelper([string]$Action) {
    # The dashboard helper, run the way the dashboard runs it.
    $output = & (Join-Path $global:OdsmSim.App 'Manage-OneDriveSyncMonitorUi.ps1') -Action $Action 6>&1 | Out-String
    $global:OdsmSim.HelperOutput.Add("$Action`: $($output.Trim())")
}
function Complete-SimUpdate([string]$Version) {
    # What the updater does after the install: the new monitor starts, then the result is recorded.
    $sim = $global:OdsmSim
    Start-SimMonitor -Version $Version
    & $sim.Updater { Save-UpdateStatus -Result 'Updated' -Detail 'updated by the simulated updater' }
}

# ---- A fresh world for each scenario -------------------------------------------------------------
$script:Day = '2026-12-09'   # the simulated night; always in the past of the wall clock
function Reset-SimWorld {
    param([string]$StartVietnam, [hashtable]$Config = @{})
    $sim = $global:OdsmSim
    if ($sim.Sup -and $sim.Sup.Mutex) { Stop-SimSupervisorProcess 'reset' }
    foreach ($path in @($sim.Lib, $sim.Sources, $sim.CloudStore, $sim.Snapshot, (Join-Path $sim.App 'pulls'))) { if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Recurse -Force } }
    foreach ($name in 'config.json', 'update-status.json', 'update.request', 'state.json', 'monitor.log', 'cloud-backup.log', 'cloud-backup.stop') {
        $path = Join-Path $sim.App $name; if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    }
    foreach ($path in @($sim.Lib, $sim.LibraryRoot, $sim.CloudStore)) { New-Item -ItemType Directory -Force -Path $path | Out-Null }
    foreach ($list in 'Sent', 'CloudWrites', 'UnknownGraph', 'GraphLog', 'ProcessStarts', 'Installs', 'ReleaseLookups', 'MonitorErrors', 'SupervisorCrashes', 'RunStarts', 'Events', 'EventLog', 'HelperOutput', 'Kills') {
        $sim[$list] = New-Object 'System.Collections.Generic.List[object]'
    }
    $sim.Run = @{ OneDriveMultiLibrarySync = $sim.RunCommand }
    $sim.NotInSync = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $sim.SlowPrefixes = @{}; $sim.GraphHook = $null; $sim.Hb = $null; $sim.LatestTag = 'v1.8.0'; $sim.OneDriveRecoveries = 0; $sim.MonitorMs = 0
    $sim.OnHandover = { Add-SimEventAfter 120 'updater installed the release' { Complete-SimUpdate '1.8.1' } }
    $sim.Sup = @{ Alive = $false; StartRequested = $false; Executing = $false; Dying = $false; Mutex = $null; StartedUtc = $null; StartedOverride = $null
        Starts = (New-Object 'System.Collections.Generic.List[object]'); Exits = (New-Object 'System.Collections.Generic.List[object]') }
    $sim.Monitor = @{ Alive = $false; NextUtc = [DateTime]::MaxValue; Cycles = 0; Starts = 0; Handover = $false }
    $sim.Until = [DateTime]::MaxValue

    # The cloud and the local copy as they were a week ago: twelve files, tracked and in sync.
    $sim.Now = ConvertFrom-SimVietnam '2026-12-01 09:00'
    $sim.Cloud = @{ DriveId = 'drive-pc01'; RootId = 'root-pc01'; Next = 100; Items = @{}
        ByPath = [hashtable]::new([StringComparer]::OrdinalIgnoreCase); Log = (New-Object 'System.Collections.Generic.List[string]') }
    $sim.Cloud.Items['root-pc01'] = @{ Id = 'root-pc01'; Name = 'root'; ParentId = ''; IsFolder = $true; IsRoot = $true; Version = 1; Size = 0; Modified = $sim.Now; Deleted = $false }
    $sim.Cloud.Log.Add('root-pc01')
    $sim.Mapping = [pscustomobject]@{ Id = 'lib-pc01'; Name = 'Projects'; SourceRoot = $sim.LibraryRoot; LibraryWebUrl = 'https://example.invalid/sites/projects/Shared Documents'
        TenantId = 'tenant-pc01'; Account = 'sync-pc01@example.invalid'; Kind = 'SharePoint'; Status = 'Discovered' }
    $folder = Join-Path $sim.Lib $sim.Mapping.Id
    New-Item -ItemType Directory -Force -Path $folder | Out-Null
    $state = Read-CloudState -Path (Join-Path $folder 'none.json')
    $tracked = @(foreach ($i in 1..6) { 'P100\drawing-{0:00}.dwg' -f $i; 'P200\spec-{0:00}.docx' -f $i })
    foreach ($path in $tracked) {
        $item = Set-SimCloudFile $path ("$path revision A")
        Sync-SimDown $path
        $local = Get-Item -LiteralPath (Get-SimLocalPath $path)
        $state.Files[$path] = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature $local) -RemoteItem (ConvertTo-SimGraphItem $item) -ContentHash (Get-CloudFileHash -LiteralPath $local.FullName -Algorithm SHA256).Hash
    }
    $state.Initialized = $true
    $state.RemoteDeltaLink = 'https://graph.microsoft.com/v1.0/drives/drive-pc01/root/delta?token=' + $sim.Cloud.Log.Count
    Save-CloudState -State $state -Path (Join-Path $folder 'state.json')
    Save-LibraryJson ([pscustomobject]@{ DriveId = $sim.Cloud.DriveId; Account = $sim.Mapping.Account; TenantId = $sim.Mapping.TenantId }) (Join-Path $folder 'permission.json')

    # Yesterday's run happened and was reported; the monitor has run for days.
    $settings = [ordered]@{ WebhookUrl = 'https://example.invalid/hook'; ComputerName = 'PC01'; NotifyItEmailEnabled = $true; AutoUpdateEnabled = $true
        SafeRecoveryEnabled = $true; Repository = 'example/odsm'; UpdateTime = '04:15'; ForcedSyncEnabled = $true; ForcedSyncTime = '05:00'
        ForcedSyncTimeZone = 'SE Asia Standard Time'; ForcedSyncMaxMinutes = 150; ForcedSyncSettleMinutes = 30; ForcedSyncCatchUpHours = 3
        HandoffMinutes = 10; TransferThreads = 1 }
    foreach ($key in $Config.Keys) { $settings[$key] = $Config[$key] }
    Save-LibraryJson ([pscustomobject]$settings) (Join-Path $sim.App 'config.json')
    Save-LibraryJson ([pscustomobject]@{ RunId = '20261208-0500'; Trigger = 'Schedule'; DueLocal = '2026-12-08T05:00:00'; StartedUtc = '2026-12-07T22:00:05.0000000Z'
        FinishedUtc = '2026-12-07T22:20:00.0000000Z'; DeadlineUtc = '2026-12-08T00:30:05.0000000Z'; HeartbeatUtc = '2026-12-07T22:20:00.0000000Z'; Status = 'Completed'; Stage = 'Done'
        CurrentLibrary = ''; OneDriveRunning = $true; Libraries = @(); Summary = '1 library is up to date.' }) (Join-Path $sim.Lib 'forced-sync.json')
    Save-LibraryJson ([pscustomobject]@{ LastScheduledRunId = '20261208-0500' }) (Join-Path $sim.Lib 'forced-sync-schedule.json')
    Save-LibraryJson ([pscustomobject]@{ RunId = '20261208-0500'; PausedRunId = '' }) (Join-Path $sim.Lib 'forced-sync-reported.json')
    Save-LibraryJson ([pscustomobject]@{ CheckedUtc = '2026-12-07T21:15:30.0000000Z'; AttemptUtc = ''; Trigger = 'Schedule'; CurrentVersion = '1.8.0'; TargetVersion = ''
        Result = 'UpToDate'; Detail = 'Version 1.8.0 is the latest release.' }) (Join-Path $sim.App 'update-status.json')

    $sim.Now = ConvertFrom-SimVietnam $StartVietnam
    $sim.OneDriveRunning = $true; $sim.OneDriveStartedUtc = $sim.Now.AddDays(-1)
    & $sim.Mon { $script:UpdateStartPending = $false; $script:LastGoodConfig = $null; $script:MonitorVersion = '1.8.0' }
    $sim.Monitor.Alive = $true; $sim.Monitor.NextUtc = $sim.Now
    $sim.Sup.StartRequested = $true; $sim.Sup.StartedOverride = $sim.Now.AddDays(-1)
}

# ---- Checks and reading what the product wrote ----------------------------------------------------
function Check([string]$Id, $Condition, [string]$Message, [string]$Bug = '') {
    $ok = [bool]$Condition
    $global:OdsmSim.Checks.Add([pscustomobject]@{ Scenario = $script:Scenario; Id = $Id; Ok = $ok; Message = $Message; Bug = $Bug })
    $label = if ($ok) { 'PASS' } else { 'FAIL' }
    $tag = if ($Bug -and -not $ok) { " [PRODUCT BUG $Bug]" } else { '' }
    Write-Host ('  {0} {1}{2}: {3}' -f $label, $Id, $tag, $Message)
}
function Read-SimRecord { $path = Join-Path $global:OdsmSim.Lib 'forced-sync.json'; if (Test-Path -LiteralPath $path) { return ([IO.File]::ReadAllText($path) | ConvertFrom-Json) } }
function Read-SimJson([string]$Path) { if (Test-Path -LiteralPath $Path) { return ([IO.File]::ReadAllText($Path) | ConvertFrom-Json) } }
function ConvertFrom-SimO($Text) { if (-not $Text) { return $null }; return [DateTime]::Parse([string]$Text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime() }
function Get-SimReports { return , @($global:OdsmSim.Sent | Where-Object { $_.Reason -eq 'forced-sync' }) }
function Get-SimLibraryState { return (Read-CloudState -Path (Join-Path (Join-Path $global:OdsmSim.Lib $global:OdsmSim.Mapping.Id) 'state.json')) }
function Test-SimBetween($Utc, [string]$From, [string]$To) { return ($null -ne $Utc -and $Utc -ge (ConvertFrom-SimVietnam $From) -and $Utc -le (ConvertFrom-SimVietnam $To)) }
function Show-SimRecord($Record) { if ($null -eq $Record) { return 'no record' }; return ('{0} {1} {2} started {3}: {4}' -f $Record.RunId, $Record.Trigger, $Record.Status, (Format-SimVietnam (ConvertFrom-SimO $Record.StartedUtc)), $Record.Summary) }
function Add-SimBatch([string]$Folder, [string]$Prefix, [int]$Count) {
    # New files that reached the cloud and the local disk together (OneDrive synced them),
    # not tracked by the supervisor yet: each needs one Graph lookup to be verified.
    foreach ($i in 1..$Count) { $path = '{0}\{1}-{2:000}.pdf' -f $Folder, $Prefix, $i; [void](Set-SimCloudFile $path "$path content"); Sync-SimDown $path }
}

function Invoke-Scenario([string]$Name, [scriptblock]$Body) {
    if ($script:OnlyScenarios.Count -and -not @($script:OnlyScenarios | Where-Object { $Name -like ($_ + '*') }).Count) { return }
    $script:Scenario = $Name
    $started = [DateTime]::UtcNow
    Write-Host "== $Name"
    try { & $Body }
    catch { Check 'scenario-ran' $false ('the scenario threw: ' + $_.Exception.Message + ' ' + $_.InvocationInfo.PositionMessage) }
    finally {
        $sim = $global:OdsmSim
        Check 'no-cloud-write' ($sim.CloudWrites.Count -eq 0) ('cloud writes: ' + (@($sim.CloudWrites | ForEach-Object { "$($_.Method) $($_.Path) at $(Format-SimVietnam $_.AtUtc)" }) -join '; '))
        Check 'graph-known' ($sim.UnknownGraph.Count -eq 0) ('unknown Graph requests: ' + ($sim.UnknownGraph -join '; '))
        Check 'monitor-no-error' ($sim.MonitorErrors.Count -eq 0) ('monitor cycle errors: ' + ($sim.MonitorErrors -join '; '))
        Check 'supervisor-no-crash' ($sim.SupervisorCrashes.Count -eq 0) ('supervisor crashes: ' + ($sim.SupervisorCrashes -join '; '))
        Check 'alert-subject-empty' (-not @($sim.Sent | Where-Object { $_.Reason -ne 'forced-sync' -and (-not $_.HasSubject -or $_.Subject) }).Count) 'normal alerts carry an empty subject field'
        $monitorLog = Join-Path $sim.App 'monitor.log'
        $logErrors = if (Test-Path -LiteralPath $monitorLog) { @(Get-Content -LiteralPath $monitorLog | Where-Object { $_ -match ' (ERROR|WARN) ' }) } else { @() }
        Check 'monitor-log-clean' ($logErrors.Count -eq 0) ('monitor.log: ' + (@($logErrors | Select-Object -First 5) -join ' | '))
        if ($sim.Sup.Mutex) { Stop-SimSupervisorProcess 'end' }
        Write-Host ('   ({0:0}s, {1} monitor cycles in {3:0}s, {2} Graph requests)' -f ([DateTime]::UtcNow - $started).TotalSeconds, $sim.Monitor.Cycles, $sim.GraphLog.Count, ($sim.MonitorMs / 1000))
    }
}

# ---- The monitor loop body this simulation runs must match the real one --------------------------
$monitorAst = [Management.Automation.Language.Parser]::ParseFile((Join-Path $simApp 'OneDriveSyncMonitor.ps1'), [ref]$null, [ref]$null)
$loopAst = $monitorAst.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-MonitorLoop' }, $true)
$whileAst = $loopAst.Find({ param($node) $node -is [Management.Automation.Language.WhileStatementAst] }, $true)
$tryAst = $whileAst.Find({ param($node) $node -is [Management.Automation.Language.TryStatementAst] }, $true)
$realOrder = @($tryAst.Body.FindAll({ param($node) $node -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() }) -join ','
$simOrder = 'Invoke-OneDriveCheck,Get-MonitorConfig,Invoke-SafeOneDriveRecovery,Test-ForcedSyncWindow,Invoke-OneDriveStallRecovery,Invoke-SafeMultiLibraryRecovery,Invoke-PausedSyncRecovery,Invoke-ForcedSyncReport,Invoke-UpdatePolicy'

$exitCode = 1
try {
    $script:Scenario = '0-setup'
    Write-Host '== 0-setup'
    Check 'isolated' ($env:LOCALAPPDATA.StartsWith([IO.Path]::GetTempPath(), [StringComparison]::OrdinalIgnoreCase) -and $DataRoot -eq $simLib) "LOCALAPPDATA=$env:LOCALAPPDATA"
    Check 'monitor-loop-order' ($realOrder -eq $simOrder) "the real monitor loop runs $realOrder"

    # 1. A normal night: the 04:15 update check finds nothing, the 05:00 run is scheduled and
    #    completes, the monitor sends one report with a subject, and nothing more after it.
    Invoke-Scenario '1-normal-night' {
        Reset-SimWorld -StartVietnam "$Day 04:10"
        Add-SimEvent "$Day 04:40" 'an engineer edits a drawing in SharePoint; OneDrive applies it' { [void](Set-SimCloudFile 'P100\drawing-03.dwg' 'drawing 03 revision B'); Sync-SimDown 'P100\drawing-03.dwg' }
        Add-SimEvent "$Day 05:00" 'a site photo is uploaded in SharePoint; OneDrive downloads it' { [void](Set-SimCloudFile 'P200\site-photo.jpg' 'photo'); Sync-SimDown 'P200\site-photo.jpg' }
        Invoke-SimUntil "$Day 05:40"
        $sim = $global:OdsmSim
        $status = Read-SimJson (Join-Path $sim.App 'update-status.json')
        Check 'update-0415' ($sim.ReleaseLookups.Count -eq 1 -and (Test-SimBetween $sim.ReleaseLookups[0] "$Day 04:15" "$Day 04:16") -and $status.Result -eq 'UpToDate' -and $status.Trigger -eq 'Schedule') ("release lookups at " + (@($sim.ReleaseLookups | ForEach-Object { Format-SimVietnam $_ }) -join ', ') + "; status $($status.Result)/$($status.Trigger)")
        $record = Read-SimRecord
        Check 'run-0500' ($record.RunId -eq '20261209-0500' -and $record.Trigger -eq 'Schedule' -and $record.DueLocal -eq '2026-12-09T05:00:00' -and (Test-SimBetween (ConvertFrom-SimO $record.StartedUtc) "$Day 05:00" "$Day 05:01")) (Show-SimRecord $record)
        Check 'run-completed' ($record.Status -eq 'Completed' -and $record.Stage -eq 'Done' -and @($record.Libraries)[0].Status -eq 'Completed') (Show-SimRecord $record)
        Check 'run-saw-changes' ([int]@($record.Libraries)[0].CloudChanges -ge 1 -and [int]@($record.Libraries)[0].LocalSwept -ge 12) ("CloudChanges $(@($record.Libraries)[0].CloudChanges), LocalSwept $(@($record.Libraries)[0].LocalSwept)")
        $reports = Get-SimReports
        Check 'one-report' ($reports.Count -eq 1) "$($reports.Count) forced-sync reports"
        Check 'report-subject' ($reports.Count -and $reports[0].Subject -eq 'Forced sync Completed: PC01 (run 20261209-0500)' -and $reports[0].Status -eq 'Completed' -and $reports[0].Text -match 'Projects \(Completed\)') ("subject '" + $(if ($reports.Count) { $reports[0].Subject }) + "'")
        Check 'report-after-finish' ($reports.Count -and $reports[0].AtUtc -ge (ConvertFrom-SimO $record.FinishedUtc) -and ($reports[0].AtUtc - (ConvertFrom-SimO $record.FinishedUtc)).TotalMinutes -le 2) ('sent ' + $(if ($reports.Count) { Format-SimVietnam $reports[0].AtUtc }) + ', finished ' + (Format-SimVietnam (ConvertFrom-SimO $record.FinishedUtc)))
        Invoke-SimUntil "$Day 05:55"
        Check 'no-second-report' ((Get-SimReports).Count -eq 1 -and (Read-SimJson (Join-Path $sim.Lib 'forced-sync-reported.json')).RunId -eq '20261209-0500') "$((Get-SimReports).Count) reports by 05:55"
        Check 'no-install' ($sim.Installs.Count -eq 0) "$($sim.Installs.Count) installs"
    }

    # 2a. A newer release and a manual update request at 05:05 while the run is Running.
    Invoke-Scenario '2a-update-during-run' {
        Reset-SimWorld -StartVietnam "$Day 04:50"
        $global:OdsmSim.SlowPrefixes['P300\'] = 20
        Add-SimEvent "$Day 05:00" 'thirty new files reach SharePoint and the disk' { Add-SimBatch 'P300' 'batch' 30 }
        Add-SimEvent "$Day 05:02" 'release 1.8.1 is published' { $global:OdsmSim.LatestTag = 'v1.8.1' }
        Add-SimEvent "$Day 05:05" 'the operator presses Update now' { Invoke-SimHelper 'UpdateNow' }
        Add-SimEvent "$Day 05:07" 'look at update-status.json' { $global:OdsmSim.Probe = Read-SimJson (Join-Path $global:OdsmSim.App 'update-status.json'); $global:OdsmSim.ProbeRequest = Test-Path -LiteralPath (Join-Path $global:OdsmSim.App 'update.request'); $global:OdsmSim.ProbeRecord = Read-SimRecord }
        Invoke-SimUntil "$Day 05:50"
        $sim = $global:OdsmSim
        Check 'running-at-0507' ($sim.ProbeRecord.Status -eq 'Running') (Show-SimRecord $sim.ProbeRecord)
        Check 'deferred-at-0507' ($sim.Probe.Result -eq 'Deferred' -and $sim.Probe.Trigger -eq 'Manual' -and $sim.ProbeRequest) ("update-status $($sim.Probe.Result)/$($sim.Probe.Trigger), request kept: $($sim.ProbeRequest)")
        $record = Read-SimRecord; $finished = ConvertFrom-SimO $record.FinishedUtc
        Check 'run-completed' ($record.RunId -eq '20261209-0500' -and $record.Status -eq 'Completed') (Show-SimRecord $record)
        Check 'no-install-while-running' (-not @($sim.Installs | Where-Object { $null -eq $finished -or $_.AtUtc -lt $finished }).Count) ('installs at ' + (@($sim.Installs | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', ') + '; run finished ' + (Format-SimVietnam $finished))
        Check 'installed-after-run' ($sim.Installs.Count -eq 1 -and $sim.Installs[0].Version -eq '1.8.1' -and ($sim.Installs[0].AtUtc - $finished).TotalMinutes -le 2) ("$($sim.Installs.Count) installs")
        Check 'request-consumed' (-not (Test-Path -LiteralPath (Join-Path $sim.App 'update.request'))) 'update.request removed when the install started'
        Check 'one-report' ((Get-SimReports).Count -eq 1 -and (Get-SimReports)[0].Status -eq 'Completed') "$((Get-SimReports).Count) reports"
    }

    # 2b. An update that is installing at 04:58: the installer pauses sync; the supervisor runs
    #     the day's run when the install turns sync back on (catch-up, still the 05:00 run).
    Invoke-Scenario '2b-update-installing-at-0458' {
        Reset-SimWorld -StartVietnam "$Day 04:50"
        Add-SimEvent "$Day 04:55" 'release 1.8.1 is published' { $global:OdsmSim.LatestTag = 'v1.8.1' }
        Add-SimEvent "$Day 04:57:30" 'the operator presses Update now' { Invoke-SimHelper 'UpdateNow' }
        $global:OdsmSim.OnHandover = {
            Add-SimEventAfter 30 'the installer asks the supervisor to stop' {
                $sim = $global:OdsmSim
                & $sim.Instances { param($Install, $Mutex) Stop-OneDriveMonitorProcesses -InstallPath $Install -SupervisorWaitSeconds 0 -SupervisorMutexName $Mutex } $sim.App $sim.MutexName
                $sim.StopText = [IO.File]::ReadAllText((Join-Path $sim.Lib 'supervisor.stop'))
            }
            Add-SimEvent "$Day 05:03" 'the installer turns sync back on' { & (Join-Path $global:OdsmSim.App 'MultiLibrarySync.ps1') -Enable -DataRoot $global:OdsmSim.Lib }
            Add-SimEvent "$Day 05:03:30" 'the new monitor starts; the updater records Updated' { Complete-SimUpdate '1.8.1' }
        }
        Invoke-SimUntil "$Day 05:45"
        $sim = $global:OdsmSim
        Check 'install-started-0458' ($sim.Installs.Count -eq 1 -and (Test-SimBetween $sim.Installs[0].AtUtc "$Day 04:57" "$Day 04:59")) ('installs at ' + (@($sim.Installs | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', '))
        Check 'installer-paused-sync' ($sim.StopText -match '^interactive \d+ ') "supervisor.stop said '$($sim.StopText)'"
        Check 'no-run-while-paused' (-not @($sim.RunStarts | Where-Object { $_.AtUtc -lt (ConvertFrom-SimVietnam "$Day 05:03") }).Count) ('run starts at ' + (@($sim.RunStarts | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', '))
        $record = Read-SimRecord
        Check 'run-after-install' ($record.RunId -eq '20261209-0500' -and $record.Trigger -eq 'Schedule' -and $record.Status -eq 'Completed' -and (Test-SimBetween (ConvertFrom-SimO $record.StartedUtc) "$Day 05:03" "$Day 05:05")) (Show-SimRecord $record)
        $reports = Get-SimReports
        Check 'one-report-not-paused' ($reports.Count -eq 1 -and $reports[0].Status -eq 'Completed' -and $reports[0].Text -notmatch 'paused') ("reports: " + (@($reports | ForEach-Object { $_.Subject }) -join '; '))
        $status = Read-SimJson (Join-Path $sim.App 'update-status.json')
        Check 'updated' ($status.CurrentVersion -eq '1.8.1' -and $status.Result -in @('Updated', 'UpToDate') -and $sim.Installs.Count -eq 1) "update-status.json: $($status.Result) $($status.CurrentVersion) ($($status.Trigger))"
    }

    # 2c. The race the installer's own check leaves open: a manual update picked up at 04:59:30
    #     passes the installer's "no forced sync is running" check just before 05:00; the run
    #     starts; the installer then pauses sync. The plan: never update in the middle of a forced
    #     sync, and the team gets current data each morning.
    Invoke-Scenario '2c-update-races-the-0500-start' {
        Reset-SimWorld -StartVietnam "$Day 04:50:30"
        $global:OdsmSim.SlowPrefixes['P300\'] = 20
        Add-SimEvent "$Day 04:55" 'release 1.8.1 is published' { $global:OdsmSim.LatestTag = 'v1.8.1' }
        Add-SimEvent "$Day 04:59" 'the operator presses Update now' { Invoke-SimHelper 'UpdateNow' }
        Add-SimEvent "$Day 05:00" 'thirty new files reach SharePoint and the disk' { Add-SimBatch 'P300' 'batch' 30 }
        $global:OdsmSim.OnHandover = {
            Add-SimEvent "$Day 04:59:58" 'the installer reads forced-sync.json: no run is going on' { $global:OdsmSim.InstallerSaw = [string](Read-SimRecord).Status }
            Add-SimEvent "$Day 05:00:40" 'the installer asks the supervisor to stop' {
                $sim = $global:OdsmSim
                $sim.RecordAtStop = Read-SimRecord
                & $sim.Instances { param($Install, $Mutex) Stop-OneDriveMonitorProcesses -InstallPath $Install -SupervisorWaitSeconds 0 -SupervisorMutexName $Mutex } $sim.App $sim.MutexName
            }
            Add-SimEvent "$Day 05:03" 'the installer turns sync back on' { & (Join-Path $global:OdsmSim.App 'MultiLibrarySync.ps1') -Enable -DataRoot $global:OdsmSim.Lib }
            Add-SimEvent "$Day 05:03:30" 'the new monitor starts; the updater records Updated' { Complete-SimUpdate '1.8.1' }
        }
        Invoke-SimUntil "$Day 05:50"
        $sim = $global:OdsmSim; $record = Read-SimRecord
        Check 'installer-check-passed' ($sim.Installs.Count -eq 1 -and (Test-SimBetween $sim.Installs[0].AtUtc "$Day 04:59" "$Day 05:00") -and $sim.InstallerSaw -eq 'Completed') ("install at $(if ($sim.Installs.Count) { Format-SimVietnam $sim.Installs[0].AtUtc }), the installer saw '$($sim.InstallerSaw)'")
        Check 'run-running-at-stop' ($sim.RecordAtStop.RunId -eq '20261209-0500' -and $sim.RecordAtStop.Status -eq 'Running') ('at 05:00:40: ' + (Show-SimRecord $sim.RecordAtStop))
        # Contract 3: the update's pause stops the run; it continues as '<RunId>-2' once the update is done.
        Check 'day-run-completes' ($record.RunId -match '^20261209-0500(-\d+)?$' -and $record.Status -eq 'Completed') ((Show-SimRecord $record) + '; run starts ' + (@($sim.RunStarts | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', ')) 'B3'
        $reports = Get-SimReports
        Check 'report-not-paused' ($reports.Count -eq 1 -and $reports[0].Text -notmatch 'paused for a manual action') ('reports: ' + (@($reports | ForEach-Object { $_.Text }) -join '; ')) 'B3'
    }

    # 3a. The supervisor dies mid-Transfers; the monitor restarts it; the same run resumes.
    Invoke-Scenario '3a-crash-restarted-by-monitor' {
        Reset-SimWorld -StartVietnam "$Day 04:55"
        $global:OdsmSim.SlowPrefixes['P300\'] = 20
        Add-SimEvent "$Day 05:00" 'thirty new files reach SharePoint and the disk' { Add-SimBatch 'P300' 'batch' 30 }
        $global:OdsmSim.KillAfter = 6
        $global:OdsmSim.GraphHook = {
            param($Kind, $Path)
            $sim = $global:OdsmSim
            if ($null -ne $sim.Hb -and [string]$sim.Hb.Record.Stage -eq 'Transfers' -and $Path -like 'P300\*' -and --$sim.KillAfter -eq 0) { $sim.GraphHook = $null; Stop-SimSupervisorKill }
        }
        Invoke-SimUntil "$Day 05:45"
        $sim = $global:OdsmSim; $record = Read-SimRecord
        Check 'killed-in-transfers' ($sim.Kills.Count -eq 1) ('killed at ' + (@($sim.Kills | ForEach-Object { Format-SimVietnam $_ }) -join ', '))
        Check 'restarted' ($sim.Sup.Starts.Count -eq 2 -and $sim.Kills.Count -and ($sim.Sup.Starts[1] - $sim.Kills[0]).TotalMinutes -le 6) ('supervisor starts ' + (@($sim.Sup.Starts | ForEach-Object { Format-SimVietnam $_ }) -join ', '))
        Check 'resumed-same-run' (@($sim.RunStarts | Where-Object { $_.RunId -eq '20261209-0500' }).Count -eq 2 -and $sim.RunStarts[-1].Stage -eq 'Transfers') ('run starts ' + (@($sim.RunStarts | ForEach-Object { "$($_.RunId)/$($_.Stage)" }) -join ', '))
        Check 'run-completed' ($record.RunId -eq '20261209-0500' -and $record.Status -eq 'Completed' -and [int]@($record.Libraries)[0].Pending -eq 0) (Show-SimRecord $record)
        Check 'one-report' ((Get-SimReports).Count -eq 1 -and (Get-SimReports)[0].Status -eq 'Completed') ('reports: ' + (@(Get-SimReports | ForEach-Object { $_.Subject }) -join '; '))
    }

    # 3b. The supervisor dies mid-Transfers and nothing restarts it (automatic restart is off):
    #     the monitor reports Failed once after 15 minutes; when sync is turned on again the
    #     same RunId resumes and closes, and it is not reported a second time.
    Invoke-Scenario '3b-crash-reported-then-resumed' {
        Reset-SimWorld -StartVietnam "$Day 04:55" -Config @{ SafeRecoveryEnabled = $false }
        $global:OdsmSim.SlowPrefixes['P300\'] = 20
        Add-SimEvent "$Day 05:00" 'thirty new files reach SharePoint and the disk' { Add-SimBatch 'P300' 'batch' 30 }
        $global:OdsmSim.KillAfter = 6
        $global:OdsmSim.GraphHook = {
            param($Kind, $Path)
            $sim = $global:OdsmSim
            if ($null -ne $sim.Hb -and [string]$sim.Hb.Record.Stage -eq 'Transfers' -and $Path -like 'P300\*' -and --$sim.KillAfter -eq 0) { $sim.GraphHook = $null; Stop-SimSupervisorKill }
        }
        Add-SimEvent "$Day 05:40" 'the operator turns sync back on' { Invoke-SimHelper 'StartSync' }
        Invoke-SimUntil "$Day 05:39"
        $sim = $global:OdsmSim
        $killed = if ($sim.Kills.Count) { $sim.Kills[0] } else { $null }
        $reports = Get-SimReports
        Check 'killed-in-transfers' ($null -ne $killed -and $sim.Sup.Starts.Count -eq 1) ('killed at ' + (Format-SimVietnam $killed))
        Check 'failed-once-after-15min' ($reports.Count -eq 1 -and $reports[0].Status -eq 'Failed' -and $reports[0].Subject -eq 'Forced sync Failed: PC01 (run 20261209-0500)' -and
            $reports[0].Text -match 'stopped during the run \(last stage: Transfers\)' -and ($reports[0].AtUtc - $killed).TotalMinutes -gt 15 -and ($reports[0].AtUtc - $killed).TotalMinutes -le 17.5) ('reports: ' + (@($reports | ForEach-Object { "$($_.Subject) at $(Format-SimVietnam $_.AtUtc)" }) -join '; '))
        Invoke-SimUntil "$Day 06:15"
        $record = Read-SimRecord
        Check 'resumed-same-run' ($sim.Sup.Starts.Count -eq 2 -and @($sim.RunStarts | Where-Object { $_.RunId -eq '20261209-0500' }).Count -eq 2 -and $record.RunId -eq '20261209-0500' -and $record.Status -eq 'Completed') (Show-SimRecord $record)
        # Contract 6: the stale-heartbeat Failed report gets exactly one follow-up with the real result.
        $subjects = @(Get-SimReports | ForEach-Object { $_.Subject })
        Check 'one-follow-up-report' ($subjects.Count -eq 2 -and $subjects[0] -eq 'Forced sync Failed: PC01 (run 20261209-0500)' -and $subjects[1] -eq 'Forced sync Completed: PC01 (run 20261209-0500)') ('reports: ' + ($subjects -join '; '))
    }

    # 4a. The machine is off from 04:00 to 07:30: the run starts at 07:30 (within 3 hours).
    Invoke-Scenario '4a-catch-up-at-0730' {
        Reset-SimWorld -StartVietnam "$Day 03:55"
        Add-SimEvent "$Day 04:00" 'power off' { Stop-SimMachine }
        Add-SimEvent "$Day 07:30" 'power on and logon' { Start-SimMachine }
        Invoke-SimUntil "$Day 08:10"
        $record = Read-SimRecord; $started = ConvertFrom-SimO $record.StartedUtc
        Check 'run-at-0730' ($record.RunId -eq '20261209-0500' -and $record.Trigger -eq 'Schedule' -and (Test-SimBetween $started "$Day 07:30" "$Day 07:32")) (Show-SimRecord $record)
        Check 'run-completed' ($record.Status -eq 'Completed' -and $null -ne $started -and ((ConvertFrom-SimO $record.DeadlineUtc) - $started).TotalMinutes -eq 150) (Show-SimRecord $record)
        Check 'one-report' ((Get-SimReports).Count -eq 1 -and (Get-SimReports)[0].Status -eq 'Completed') ('reports: ' + (@(Get-SimReports | ForEach-Object { $_.Subject }) -join '; '))
    }

    # 4b. Off until 08:30: the day's run is recorded missed (Failed) and reported once.
    Invoke-Scenario '4b-missed-at-0830' {
        Reset-SimWorld -StartVietnam "$Day 03:55"
        Add-SimEvent "$Day 04:00" 'power off' { Stop-SimMachine }
        Add-SimEvent "$Day 08:30" 'power on and logon' { Start-SimMachine }
        Invoke-SimUntil "$Day 09:10"
        $record = Read-SimRecord; $reports = Get-SimReports
        Check 'no-run' ($global:OdsmSim.RunStarts.Count -eq 0) ('run starts at ' + (@($global:OdsmSim.RunStarts | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', '))
        Check 'recorded-missed' ($record.RunId -eq '20261209-0500' -and $record.Status -eq 'Failed' -and $record.Summary -match 'missed' -and -not $record.StartedUtc) (Show-SimRecord $record)
        Check 'reported-once' ($reports.Count -eq 1 -and $reports[0].Subject -eq 'Forced sync Failed: PC01 (run 20261209-0500)' -and $reports[0].Text -match 'missed') ('reports: ' + (@($reports | ForEach-Object { $_.Subject }) -join '; '))
    }

    # 4c. The machine sleeps from 04:00 to 08:30 (processes suspended, not restarted). The
    #     supervisor was not running at 05:00 either; the plan does not run a forced sync in
    #     working hours ("later than that ... not run (engineers are working)").
    Invoke-Scenario '4c-sleep-until-0830' {
        Reset-SimWorld -StartVietnam "$Day 03:55"
        Add-SimEvent "$Day 04:00" 'the machine sleeps until 08:30' { $sim = $global:OdsmSim; $sim.Now = ConvertFrom-SimVietnam "$Day 08:30"; $sim.Monitor.NextUtc = $sim.Now }
        Invoke-SimUntil "$Day 09:10"
        $record = Read-SimRecord
        Check 'no-run-in-working-hours' (-not @($global:OdsmSim.RunStarts | Where-Object { $_.AtUtc -gt (ConvertFrom-SimVietnam "$Day 08:00") }).Count) ('run starts at ' + (@($global:OdsmSim.RunStarts | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', ') + '; ' + (Show-SimRecord $record)) 'B1'
        Check 'recorded-missed' ($record.RunId -eq '20261209-0500' -and $record.Status -eq 'Failed' -and $record.Summary -match 'missed') (Show-SimRecord $record) 'B1'
    }

    # 5a. The operator pauses sync with the helper (-Disable) before 05:00: no run, one report.
    Invoke-Scenario '5a-operator-pause' {
        Reset-SimWorld -StartVietnam "$Day 04:25"
        Add-SimEvent "$Day 04:30" 'the operator pauses sync from the dashboard' { Invoke-SimHelper 'StopSync' }
        Invoke-SimUntil "$Day 05:30"
        $sim = $global:OdsmSim
        $stopText = [IO.File]::ReadAllText((Join-Path $sim.Lib 'supervisor.stop'))
        Check 'operator-stop-file' ($stopText -match '^operator \d{4}-\d\d-\d\dT' -and -not $sim.Run.ContainsKey('OneDriveMultiLibrarySync')) "supervisor.stop '$stopText', Run entry present: $($sim.Run.ContainsKey('OneDriveMultiLibrarySync'))"
        Check 'supervisor-stopped' ($sim.Sup.Exits.Count -ge 1 -and $sim.Sup.Exits[0].Why -eq 'exited' -and (Test-SimBetween $sim.Sup.Exits[0].AtUtc "$Day 04:30" "$Day 04:32") -and $sim.Sup.Starts.Count -eq 1) ('exits ' + (@($sim.Sup.Exits | ForEach-Object { "$($_.Why) $(Format-SimVietnam $_.AtUtc)" }) -join ', '))
        Check 'no-run' ($sim.RunStarts.Count -eq 0 -and (Read-SimRecord).RunId -eq '20261208-0500') ('run starts ' + $sim.RunStarts.Count)
        $reports = Get-SimReports
        Check 'paused-report' ($reports.Count -eq 1 -and $reports[0].Subject -eq 'Forced sync Failed: PC01 (run 20261209-0500)' -and $reports[0].Text -match 'sync is paused' -and (Test-SimBetween $reports[0].AtUtc "$Day 05:00" "$Day 05:02")) ('reports: ' + (@($reports | ForEach-Object { "$($_.Subject) at $(Format-SimVietnam $_.AtUtc)" }) -join '; '))
        Check 'paused-marker' ((Read-SimJson (Join-Path $sim.Lib 'forced-sync-reported.json')).PausedRunId -eq '20261209-0500') 'forced-sync-reported.json PausedRunId'
        Invoke-SimUntil "$Day 06:00"
        Check 'no-second-report' ((Get-SimReports).Count -eq 1 -and $sim.Sup.Starts.Count -eq 1) "$((Get-SimReports).Count) reports, $($sim.Sup.Starts.Count) supervisor starts"
    }

    # 5b. A dashboard paused sync for one action and died: the monitor resumes sync; the run goes ahead.
    Invoke-Scenario '5b-dead-dashboard-pause' {
        Reset-SimWorld -StartVietnam "$Day 04:45"
        $dead = 999996; while (Microsoft.PowerShell.Management\Get-Process -Id $dead -ErrorAction SilentlyContinue) { $dead -= 4 }
        $global:OdsmSim.DeadPid = $dead
        Add-SimEvent "$Day 04:50" 'a dashboard pauses sync for a review action, then crashes' {
            $sim = $global:OdsmSim
            [IO.File]::WriteAllText((Join-Path $sim.Lib 'supervisor.stop'), ('interactive {0} {1}' -f $sim.DeadPid, $sim.Now.ToString('o')))
            $sim.Run.Remove('OneDriveMultiLibrarySync')
        }
        Invoke-SimUntil "$Day 05:40"
        $sim = $global:OdsmSim; $record = Read-SimRecord
        $enable = @($sim.ProcessStarts | Where-Object { $_.Enable })
        Check 'monitor-resumed-sync' ($enable.Count -eq 1 -and (Test-SimBetween $enable[0].AtUtc "$Day 04:50" "$Day 04:52") -and $sim.Run['OneDriveMultiLibrarySync'] -eq $sim.RunCommand -and -not (Test-Path -LiteralPath (Join-Path $sim.Lib 'supervisor.stop'))) ('-Enable at ' + (@($enable | ForEach-Object { Format-SimVietnam $_.AtUtc }) -join ', '))
        Check 'run-0500' ($record.RunId -eq '20261209-0500' -and $record.Status -eq 'Completed' -and (Test-SimBetween (ConvertFrom-SimO $record.StartedUtc) "$Day 05:00" "$Day 05:01")) (Show-SimRecord $record)
        Check 'one-report-not-paused' ((Get-SimReports).Count -eq 1 -and (Get-SimReports)[0].Status -eq 'Completed') ('reports: ' + (@(Get-SimReports | ForEach-Object { $_.Subject }) -join '; '))
    }

    # 6. Transfers never finish (every lookup in P400 takes three minutes): the run ends
    #    Incomplete at the 150-minute deadline and no forced work goes on after it.
    Invoke-Scenario '6-deadline' {
        Reset-SimWorld -StartVietnam "$Day 04:58"
        $global:OdsmSim.SlowPrefixes['P400\'] = 180
        Add-SimEvent "$Day 05:00" 'sixty scans reach SharePoint and the disk' { Add-SimBatch 'P400' 'scan' 60 }
        Invoke-SimUntil "$Day 07:50"
        $sim = $global:OdsmSim; $record = Read-SimRecord
        $deadline = ConvertFrom-SimO $record.DeadlineUtc; $finished = ConvertFrom-SimO $record.FinishedUtc
        Check 'deadline-150' ($null -ne $deadline -and ($deadline - (ConvertFrom-SimO $record.StartedUtc)).TotalMinutes -eq 150) (Show-SimRecord $record)
        Check 'incomplete-at-deadline' ($record.Status -eq 'Incomplete' -and $record.Summary -match 'deadline passed' -and $null -ne $finished -and $finished -ge $deadline -and ($finished - $deadline).TotalMinutes -le 4) ((Show-SimRecord $record) + '; finished ' + (Format-SimVietnam $finished))
        $late = @($sim.GraphLog | Where-Object { $_.Forced -and $null -ne $deadline -and $_.AtUtc -gt $deadline.AddMinutes(4) })
        Check 'nothing-after-deadline' ($late.Count -eq 0 -and -not @($sim.RunStarts | Where-Object { $_.AtUtc -gt $deadline }).Count -and $null -eq $script:ForcedSyncDeadlineUtc) ("$($late.Count) forced Graph requests after the deadline")
        $reports = Get-SimReports
        Check 'report-incomplete' ($reports.Count -eq 1 -and $reports[0].Subject -eq 'Forced sync Incomplete: PC01 (run 20261209-0500)' -and $reports[0].Text -match 'deadline passed') ('reports: ' + (@($reports | ForEach-Object { $_.Subject }) -join '; '))
    }

    # 7. Safety: a cloud deletion or rename is never undone by an upload (S1), and a cloud change
    #    OneDrive never applies is reported as CloudNotApplied.
    Invoke-Scenario '7-safety' {
        Reset-SimWorld -StartVietnam "$Day 04:58" -Config @{ ForcedSyncSettleMinutes = 10 }
        Add-SimEvent "$Day 05:00" 'SharePoint: a tracked drawing is deleted, a new file is renamed, a drawing is added' {
            Remove-SimCloudFile 'P100\drawing-05.dwg'
            [void](Set-SimCloudFile 'P200\untracked-old.docx' 'renamed soon'); Sync-SimDown 'P200\untracked-old.docx'
            Rename-SimCloudFile 'P200\untracked-old.docx' 'P200\untracked-new.docx'
            [void](Set-SimCloudFile 'P300\from-cloud.dwg' 'never downloaded by OneDrive')
        }
        Invoke-SimUntil "$Day 05:45"
        $sim = $global:OdsmSim; $record = Read-SimRecord; $entry = @($record.Libraries)[0]; $state = Get-SimLibraryState
        $missing = Read-LibraryCloudMissing -Folder (Join-Path $sim.Lib $sim.Mapping.Id)
        # A5: a tracked, in-sync file deleted in the cloud waits 24 hours for OneDrive (it goes to review on day 2), never uploaded.
        Check 'deleted-not-uploaded' ((Test-Path -LiteralPath (Get-SimLocalPath 'P100\drawing-05.dwg')) -and -not $sim.Cloud.ByPath.ContainsKey('P100\drawing-05.dwg') -and $missing.Since.ContainsKey('P100\drawing-05.dwg') -and @($state.ReviewPaths) -notcontains 'P100\drawing-05.dwg') ("review: $(@($state.ReviewPaths) -join ', ')")
        Check 'renamed-waits' (-not $sim.Cloud.ByPath.ContainsKey('P200\untracked-old.docx') -and -not $state.Files.ContainsKey('P200\untracked-old.docx') -and $missing.Since.ContainsKey('P200\untracked-old.docx') -and [int]$entry.WaitingForOneDrive -ge 1) ("waiting $($entry.WaitingForOneDrive), cloud-missing: $(@($missing.Since.Keys) -join ', ')")
        Check 'not-applied-recorded' ([int]$entry.CloudNotApplied -eq 2 -and @($entry.NotAppliedPaths) -contains 'P300\from-cloud.dwg' -and @($entry.NotAppliedPaths) -contains 'P200\untracked-new.docx') ("CloudNotApplied $($entry.CloudNotApplied): $(@($entry.NotAppliedPaths) -join ', ')")
        Check 'run-incomplete' ($record.Status -eq 'Incomplete' -and $record.Summary -match 'not yet applied by OneDrive') (Show-SimRecord $record)
        $reports = Get-SimReports
        Check 'one-report' ($reports.Count -eq 1 -and $reports[0].Status -eq 'Incomplete') ('reports: ' + (@($reports | ForEach-Object { $_.Subject }) -join '; '))
        $text = if ($reports.Count) { $reports[0].Text } else { '' }
        Check 'report-cloudnotapplied' ($text -match 'CloudNotApplied 2') "report: $text" 'B2'
        Check 'report-names-files' ($text.Contains('P300\from-cloud.dwg')) 'the report names the cloud changes OneDrive has not applied' 'B2'
        # The next morning (24 hours later) the waiting file goes to review; still nothing is uploaded.
        Add-SimEvent "$Day 05:46" 'power off' { Stop-SimMachine }
        Add-SimEvent '2026-12-10 05:30' 'power on and logon' { Start-SimMachine }
        Invoke-SimUntil '2026-12-10 06:20'
        $state = Get-SimLibraryState; $record = Read-SimRecord
        Check 'day2-run' ($record.RunId -eq '20261210-0500') (Show-SimRecord $record)
        Check 'day2-review-no-upload' (@($state.ReviewPaths) -contains 'P200\untracked-old.docx' -and (Test-Path -LiteralPath (Get-SimLocalPath 'P200\untracked-old.docx')) -and -not $sim.Cloud.ByPath.ContainsKey('P200\untracked-old.docx')) ("review: $(@($state.ReviewPaths) -join ', ')")
    }

    # 8. Time zone: the server clock is not on Vietnam time; the run is still at 05:00 SE Asia
    #    Standard Time, and an unknown zone id falls back to UTC+07:00. Only this process's
    #    TimeZoneInfo.Local is changed (DateTime.Now keeps the machine's offset).
    $zoneCache = [TimeZoneInfo].GetField('s_cachedData', [Reflection.BindingFlags]'NonPublic,Static').GetValue($null)
    $zoneField = $zoneCache.GetType().GetField('m_localTimeZone', [Reflection.BindingFlags]'NonPublic,Instance')
    $machineZone = [TimeZoneInfo]::Local
    foreach ($case in @(@('8a-server-in-hawaii', 'SE Asia Standard Time'), @('8b-unknown-zone-id', 'Indochina/Not-A-Zone'))) {
        $script:ZoneUnderTest = $case[1]
        Invoke-Scenario $case[0] {
            try {
                $zoneField.SetValue($zoneCache, [TimeZoneInfo]::FindSystemTimeZoneById('Hawaiian Standard Time'))
                Reset-SimWorld -StartVietnam "$Day 04:10" -Config @{ ForcedSyncTimeZone = $script:ZoneUnderTest }
                Invoke-SimUntil "$Day 05:20"
                $sim = $global:OdsmSim; $record = Read-SimRecord
                Check 'server-zone' ([TimeZoneInfo]::Local.Id -eq 'Hawaiian Standard Time') "this process runs in $([TimeZoneInfo]::Local.Id) (UTC-10, still 8 December there at 05:00 in Vietnam)"
                Check 'update-0415' ($sim.ReleaseLookups.Count -eq 1 -and (Test-SimBetween $sim.ReleaseLookups[0] "$Day 04:15" "$Day 04:16")) ('release lookups at ' + (@($sim.ReleaseLookups | ForEach-Object { Format-SimVietnam $_ }) -join ', '))
                Check 'run-0500' ($record.RunId -eq '20261209-0500' -and $record.DueLocal -eq '2026-12-09T05:00:00' -and (Test-SimBetween (ConvertFrom-SimO $record.StartedUtc) "$Day 05:00" "$Day 05:01")) (Show-SimRecord $record)
                Check 'one-report' ((Get-SimReports).Count -eq 1 -and (Get-SimReports)[0].Subject -eq 'Forced sync Completed: PC01 (run 20261209-0500)') ('reports: ' + (@(Get-SimReports | ForEach-Object { $_.Subject }) -join '; '))
            }
            finally { $zoneField.SetValue($zoneCache, $machineZone) }
        }
    }

    Write-Host '== cleanup'
    $script:Scenario = 'cleanup'
    $realRunAfter = Microsoft.PowerShell.Management\Get-ItemProperty -Path $runKeyPath -ErrorAction SilentlyContinue | Select-Object OneDriveMultiLibrarySync, OneDriveSyncMonitor, OneDriveCloudBackup | ConvertTo-Json -Compress
    Check 'real-run-key-untouched' ($realRunAfter -eq $realRunBefore) 'the real HKCU Run entries are unchanged'
    Check 'real-zone-restored' ([TimeZoneInfo]::Local.Id -eq $machineZone.Id) "TimeZoneInfo.Local is $([TimeZoneInfo]::Local.Id) again"

    $failed = @($global:OdsmSim.Checks | Where-Object { -not $_.Ok })
    $bugs = @($failed | Where-Object { $_.Bug })
    Write-Host ''
    Write-Host ('{0} checks, {1} failed ({2} marked as product bugs).' -f $global:OdsmSim.Checks.Count, $failed.Count, $bugs.Count)
    foreach ($fail in $failed) { Write-Host ('  FAIL {0} / {1}{2}' -f $fail.Scenario, $fail.Id, $(if ($fail.Bug) { " [PRODUCT BUG $($fail.Bug)]" } else { '' })) }
    $exitCode = if ($failed.Count) { 1 } else { 0 }
    if (-not $failed.Count) { Write-Host 'PASS Test-ForcedSyncSimulation' }
}
finally {
    if ($global:OdsmSim.Sup -and $global:OdsmSim.Sup.Mutex) { Stop-SimSupervisorProcess 'end' }
    foreach ($module in @($global:OdsmSim.Mon, $global:OdsmSim.Updater, $global:OdsmSim.Instances)) { if ($module) { Remove-Module -ModuleInfo $module -Force -ErrorAction SilentlyContinue } }
    foreach ($stub in 'Invoke-RestMethod', 'Invoke-WebRequest', 'Invoke-MgGraphRequest', 'Connect-MgGraph', 'Get-MgContext', 'Get-ItemProperty', 'Set-ItemProperty', 'Remove-ItemProperty',
        'New-ItemProperty', 'Get-Process', 'Start-Process', 'Stop-Process', 'Wait-Process', 'Register-ScheduledTask', 'Unregister-ScheduledTask', 'Start-ScheduledTask', 'Stop-ScheduledTask',
        'Get-ScheduledTask', 'New-ScheduledTaskAction', 'Invoke-CimMethod', 'Start-Job', 'Get-CimInstance', 'Start-Sleep') {
        Remove-Item -Path ('function:global:' + $stub) -ErrorAction SilentlyContinue
    }
    Remove-Variable -Name OdsmSim -Scope Global -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $simRoot -Recurse -Force -ErrorAction SilentlyContinue
}
exit $exitCode
