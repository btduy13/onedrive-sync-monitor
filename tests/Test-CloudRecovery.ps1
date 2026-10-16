param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
. (Join-Path $SourceRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function New-HttpFailure([int]$Status) {
    $exception = [InvalidOperationException]::new("HTTP $Status")
    $exception | Add-Member NoteProperty ResponseStatusCode $Status
    return $exception
}

& {
    $script:requests = 0
    function Invoke-CloudGraph {
        param($Method,$Uri)
        $script:requests++
        if ($Uri -match '/items/found$') { return [pscustomobject]@{id='found';folder=@{}} }
        if ($script:requests -le 20) { return @{value=@();'@odata.nextLink'="https://graph.microsoft.com/v1.0/page/$script:requests"} }
        return @{value=@(@{id='found';name='Documents'})}
    }
    $found=Find-RemoteChildByListing -DriveId d -ParentId p -Name Documents
    Assert ($found.id -eq 'found' -and $script:requests -eq 22) 'Item after page 20 was lost.'
}
& {
    function Invoke-CloudGraph { return @{value=@();'@odata.nextLink'='https://graph.microsoft.com/v1.0/repeated'} }
    $failure=''
    try { Find-RemoteChildByListing -DriveId d -ParentId p -Name Documents } catch {$failure=$_.Exception.Message}
    Assert ($failure -like '*listing incomplete*') 'Repeated nextLink falsely reported absence.'
}
& {
    $script:posts=0; $script:lookups=0
    function Start-Sleep { param($Seconds) }
    function Get-RemoteChildItem { return $null }
    function Invoke-CloudGraph {
        param($Method,$Uri,$Body)
        if ($Method -eq 'GET') { return @{id='root'} }
        $script:posts++; throw (New-HttpFailure 409)
    }
    function Find-RemoteChildByListing {
        $script:lookups++
        if($script:lookups -eq 2){return @{id='existing';folder=@{}}}
        return $null
    }
    Assert ((Ensure-RemoteFolder -DriveId d -RelativeFolder Documents) -eq 'existing') '409 did not reuse existing folder.'
    Assert ($script:posts -eq 1 -and $script:lookups -eq 2) 'Folder was posted more than once.'
}
& {
    $script:lookups=0
    function Start-Sleep { param($Seconds) }
    function Get-RemoteChildItem { return $null }
    function Invoke-CloudGraph { param($Method); if($Method -eq 'GET'){return @{id='root'}}; throw (New-HttpFailure 409) }
    function Find-RemoteChildByListing { $script:lookups++; return $null }
    $failure=''
    try { Ensure-RemoteFolder -DriveId d -RelativeFolder Documents } catch {$failure=$_.Exception.Message}
    Assert ($script:lookups -eq 3 -and (Test-LibraryReviewRequired $failure)) 'Persistent conflict did not enter manual review.'
}
& {
    function Get-RemoteChildItem { return $null }
    function Invoke-CloudGraph { param($Method); if($Method -eq 'GET'){return @{id='root'}}; throw (New-HttpFailure 409) }
    function Find-RemoteChildByListing { return @{id='wrong';file=@{}} }
    $failure=''
    try { Ensure-RemoteFolder -DriveId d -RelativeFolder Documents } catch {$failure=$_.Exception.Message}
    Assert (Test-LibraryReviewRequired $failure) 'File collision was used as a folder.'
}
& {
    $script:attempts=0
    function Start-Sleep { param($Seconds) }
    function Invoke-MgGraphRequest {
        $script:attempts++
        if($script:attempts -eq 1){throw [Threading.Tasks.TaskCanceledException]::new('localized timeout')}
        return @{id='site'}
    }
    $probe=Invoke-CloudGraph -Method GET -Uri 'https://graph.microsoft.com/v1.0/test' -MaxAttempts 2
    Assert ($probe.id -eq 'site' -and $script:attempts -eq 2) 'Typed timeout did not recover.'
}
& {
    $script:attempts=0
    function Start-Sleep { param($Seconds) }
    function Invoke-MgGraphRequest { $script:attempts++; throw [Threading.Tasks.TaskCanceledException]::new('timeout') }
    try { Invoke-CloudGraph -Method GET -Uri 'https://graph.microsoft.com/v1.0/test' -MaxAttempts 2 } catch {}
    Assert ($script:attempts -eq 2) 'Probe retries were not bounded.'
}
& {
    $script:attempts=0
    function Invoke-MgGraphRequest { $script:attempts++; throw (New-HttpFailure 403) }
    try { Invoke-CloudGraph -Method GET -Uri 'https://graph.microsoft.com/v1.0/test' -MaxAttempts 2 } catch {}
    Assert ($script:attempts -eq 1) 'Access denied was retried as transient.'
}
& {
    function Get-LibraryUserIgnored { return @() }
    function Update-LibrarySyncOptions {}
    function Resolve-SyncLibrary { throw 'Graph probe failed' }
    function Read-CloudState {
        return @{Files=@{a=@{};b=@{}};PendingPaths=@('pending');ReviewPaths=@('review1','review2');
            LastTransferUtc='2026-10-12T01:00:00Z';LastTransferAction='Pushed';LastTransferPath='a';
            TransferDay=(Get-Date).ToString('yyyy-MM-dd');PushedToday=3;PulledToday=4}
    }
    $mapping=[pscustomobject]@{Id='missing-library';Name='Test';SourceRoot='C:\test';LibraryWebUrl='';Status='Discovered'}
    $report=Invoke-LibraryCycle -Mapping $mapping -Root (Join-Path $env:TEMP ([guid]::NewGuid().ToString('N')))
    Assert ($report.Status -eq 'Blocked' -and $report.Pending -eq 1 -and $report.ReviewRequired -eq 2 -and
        $report.FilesTracked -eq 2 -and $report.PushedToday -eq 3 -and $report.PulledToday -eq 4 -and
        $report.LastTransferAction -eq 'Pushed') 'Graph failure reset saved dashboard counts.'
}
'PASS: 9 cloud recovery regression scenarios (no live data changed).'
