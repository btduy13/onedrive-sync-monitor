param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
. (Join-Path $SourceRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }

# Shared stubs for the hand-off decision: one local file that OneDrive has not synced for an hour.
function Use-UnsyncedFile([long]$CloudState = 0) {
    $script:cloudState = $CloudState
    function script:Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\lib\' + $RelativePath }
    function script:Get-CloudLocalFileItemIfPresent {
        $old = [DateTime]::UtcNow.AddHours(-1)
        return [pscustomobject]@{ PSIsContainer = $false; Name = 'x'; LastWriteTimeUtc = $old; CreationTimeUtc = $old }
    }
    function script:Test-LocalContentPresent { return $true }
    function script:Get-LibraryCloudFilesState { return $script:cloudState }
    function script:Test-LibraryFileBusy { return $false }
}
function New-HandoffState([string]$Path) {
    # First seen unsynced an hour ago, so the hand-off time has passed.
    $state = @{ HandoffSince = @{}; UnsyncedSince = [hashtable]::new([StringComparer]::OrdinalIgnoreCase) }
    $state.UnsyncedSince[$Path] = [DateTime]::UtcNow.AddHours(-1).ToString('o')
    return $state
}

# 1. Conflict-copy names are recognised from the computer name OneDrive appends.
& {
    Assert (Test-CloudConflictCopyName -RelativePath 'a\Report-PC01.docx' -ComputerName 'PC01') 'Plain conflict copy not detected.'
    Assert (Test-CloudConflictCopyName -RelativePath 'a\Report-pc01-2.docx' -ComputerName 'PC01') 'Numbered conflict copy not detected.'
    Assert (Test-CloudConflictCopyName -RelativePath 'Makefile-PC01' -ComputerName 'PC01') 'Extensionless conflict copy not detected.'
    Assert (-not (Test-CloudConflictCopyName -RelativePath 'a\Report.docx' -ComputerName 'PC01')) 'Normal file flagged.'
    Assert (-not (Test-CloudConflictCopyName -RelativePath 'a\Report-PC012.docx' -ComputerName 'PC01')) 'Longer name flagged.'
    Assert (-not (Test-CloudConflictCopyName -RelativePath 'a\PC01.docx' -ComputerName 'PC01')) 'Bare computer name flagged.'
    Assert (-not (Test-CloudConflictCopyName -RelativePath 'a\Report-PC01.docx' -ComputerName '')) 'Empty computer name matched.'
}
# 2. An unsynced file past the hand-off time waits for OneDrive while OneDrive is working:
#    uploading it here is what made OneDrive keep both copies.
& {
    Use-UnsyncedFile
    function Test-LibraryOneDriveStall { return $false }
    $decision = Get-LibraryHandoffDecision -Target @{} -State (New-HandoffState 'docs\a.txt') -Path 'docs\a.txt' -Minutes 10
    Assert ($decision.Action -eq 'Wait') "Unsynced file was uploaded while OneDrive was working ($($decision.Action))."
    Assert ($decision.UnsyncedMinutes -ge 10) 'Waiting file is no longer reported as stuck.'
}
# 3. When OneDrive reports a stall, the supervisor still rescues the file.
& {
    Use-UnsyncedFile
    function Test-LibraryOneDriveStall { return $true }
    $decision = Get-LibraryHandoffDecision -Target @{} -State (New-HandoffState 'docs\a.txt') -Path 'docs\a.txt' -Minutes 10
    Assert ($decision.Action -eq 'Proceed') 'Stalled OneDrive no longer gets a rescue upload.'
}
# 4. A conflict copy OneDrive has not synced is never uploaded here, even during a stall.
& {
    Use-UnsyncedFile
    function Test-LibraryOneDriveStall { return $true }
    $decision = Get-LibraryHandoffDecision -Target @{} -State (New-HandoffState ('docs\a-' + $env:COMPUTERNAME + '.txt')) -Path ('docs\a-' + $env:COMPUTERNAME + '.txt') -Minutes 10
    Assert ($decision.Action -eq 'Wait' -and $decision.Reason -like '*conflict copy*') 'Unsynced conflict copy was handed to the uploader.'
}
# 5. A conflict copy OneDrive already synced may still be verified (no upload race left).
& {
    Use-UnsyncedFile -CloudState 8
    function Test-LibraryOneDriveStall { return $false }
    $decision = Get-LibraryHandoffDecision -Target @{} -State (New-HandoffState ('docs\a-' + $env:COMPUTERNAME + '.txt')) -Path ('docs\a-' + $env:COMPUTERNAME + '.txt') -Minutes 10
    Assert ($decision.Action -eq 'Proceed' -and $decision.Reason -eq 'in sync') 'In-sync conflict copy could not be verified.'
}
# 6. The transfer worker refuses to create a conflict copy in the cloud.
& {
    $script:sent = 0
    function Test-CloudServerPathSupported { return $true }
    function Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\lib\' + $RelativePath }
    function Confirm-CloudLocalParentPath { }
    function Get-CloudLocalFileItemIfPresent { return [pscustomobject]@{ PSIsContainer = $false; Length = 3 } }
    function Test-LocalContentPresent { return $true }
    function Get-RemoteItem { return $null }
    function Get-CloudFileHash { return [pscustomobject]@{ Hash = 'H' } }
    function Send-CloudFile { $script:sent++; return @{ id = 'new' } }
    $result = Invoke-CloudPathRepair -Config @{ DriveId = 'd' } -RelativePath ('docs\a-' + $env:COMPUTERNAME + '-2.txt') -AutoCreateIfRemoteMissing -NoStateSave
    Assert ($script:sent -eq 0) 'Conflict copy was uploaded by the supervisor.'
    Assert ($result.Failed -eq 1 -and (Test-LibraryReviewRequired ([string]$result.Errors[0]))) 'Refused conflict copy did not enter review.'
}
# 7. A new upload that the service stores under another name is removed and sent to review.
$testFile = Join-Path $env:TEMP ('OdsmDuplicateGuard-' + [guid]::NewGuid().ToString('N') + '.bin')
[IO.File]::WriteAllBytes($testFile, [byte[]](1, 2, 3, 4, 5))
try {
    foreach ($case in @(
        @{ Name = 'session'; Switches = @{ CreateOnly = $true } },
        @{ Name = 'simple'; Switches = @{} }
    )) {
        $script:deleted = @(); $script:sessionUri = ''
        function Ensure-RemoteFolder { return 'parent' }
        function Get-CloudLocalFileItemIfPresent { return [pscustomobject]@{ PSIsContainer = $false; Length = 5 } }
        function Invoke-CloudGraph {
            param($Method, $Uri, $Body, $Headers, $InputFilePath)
            if ($Method -eq 'DELETE') { $script:deleted += @($Uri); return $null }
            if ($Uri -like '*createUploadSession*') { $script:sessionUri = $Uri; return @{ uploadUrl = 'https://upload.invalid/session' } }
            return @{ id = 'renamed'; name = 'file 1.bin'; parentReference = @{ id = 'parent' } }
        }
        function Send-CloudChunk { return @{ id = 'renamed'; name = 'file 1.bin'; parentReference = @{ id = 'parent' } } }
        $switches = $case.Switches
        $failure = ''
        try { Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $testFile -RemoteItem $null @switches } catch { $failure = $_.Exception.Message }
        Assert (Test-LibraryReviewRequired $failure) "$($case.Name): renamed upload was accepted ($failure)."
        Assert ($script:deleted.Count -eq 1 -and $script:deleted[0] -like '*/items/renamed') "$($case.Name): duplicate created by the upload was left in the cloud."
        if ($case.Name -eq 'session') { Assert ($script:sessionUri -like '*createUploadSession*') 'Create-only upload did not use an upload session.' }

        function Invoke-CloudGraph {
            param($Method, $Uri)
            if ($Method -eq 'DELETE') { $script:deleted += @($Uri); return $null }
            if ($Uri -like '*createUploadSession*') { return @{ uploadUrl = 'https://upload.invalid/session' } }
            return @{ id = 'same'; name = 'FILE.bin'; parentReference = @{ id = 'parent' } }
        }
        function Send-CloudChunk { return @{ id = 'same'; name = 'FILE.bin'; parentReference = @{ id = 'parent' } } }
        $script:deleted = @()
        $ok = Send-CloudFile -DriveId d -RelativePath 'docs\file.bin' -LocalPath $testFile -RemoteItem $null @switches
        Assert ($ok.id -eq 'same' -and $script:deleted.Count -eq 0) "$($case.Name): correctly named upload was rejected."
    }
}
finally { Remove-Item -LiteralPath $testFile -Force -ErrorAction SilentlyContinue }
'PASS: 7 duplicate-file guard scenarios (no live data changed).'
