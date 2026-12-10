param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
# The engine's log and recovery folder live under LOCALAPPDATA: keep them in a temporary folder.
$appData = Join-Path $env:TEMP ('OdsmCloudRecovery-' + [guid]::NewGuid().ToString('N'))
$env:LOCALAPPDATA = $appData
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
# 10. The 400-character limit counts the decoded path, as Microsoft does: a space is one character, not %20.
& {
    $config = @{ LibraryWebUrl = 'https://contoso.sharepoint.com/sites/Design/Shared%20Documents' }
    Assert ((Get-CloudServerPathLength -Config $config -RelativePath ('A B' + [char]0x2013 + 'C\d e.pdf')) -eq ('sites/Design/Shared Documents/A B-C/d e.pdf').Length) 'Path length was not counted decoded.'
    $base = 'sites/Design/Shared Documents/'.Length
    $fits = ('x ' * 200).Substring(0, 400 - $base - 4) + '.pdf'
    Assert (Test-CloudServerPathSupported -Config $config -RelativePath $fits) 'A 400-character decoded path with spaces was refused.'
    $long = 'y' + $fits
    Assert (-not (Test-CloudServerPathSupported -Config $config -RelativePath $long)) 'A 401-character path was accepted.'
    $message = Get-CloudServerPathLimitMessage -Config $config -RelativePath $long
    Assert ($message -like '*401 characters*at least 1 characters*' -and (Test-LibraryReviewRequired $message)) 'Path-limit message is wrong or no longer needs review.'
}
# 11. A review item flagged by the old URL-encoded count goes back to the queue; a really long one stays.
& {
    function Write-CloudLog {}
    function Resolve-CloudLocalFilePath { param($Config, $RelativePath) return 'C:\lib\' + $RelativePath }
    function Get-CloudLocalFileItemIfPresent { return $null }
    $config = @{ LibraryWebUrl = 'https://contoso.sharepoint.com/sites/Design/Shared%20Documents' }
    $fits = 'Projects ' + [char]0x2013 + ' Design\a b c.pdf'
    $long = ('z' * 380) + '\file.pdf'
    $oldReason = "Cloud path is 404 characters and exceeds Microsoft's 400-character SharePoint/OneDrive URL-path limit; shorten or move the cloud path before retrying."
    $state = @{ Files = @{}; PendingPaths = @(); ReviewPaths = @($fits, $long, 'other.dgn')
        ReviewReasons = @{ $fits = $oldReason; $long = $oldReason; 'other.dgn' = 'Local and cloud versions have no verified common baseline' } }
    $changed = Update-LibraryReviewPaths -Target $config -State $state -Folder 'f'
    Assert ($changed -eq 1 -and @($state.PendingPaths) -contains $fits -and @($state.ReviewPaths) -notcontains $fits -and -not $state.ReviewReasons.ContainsKey($fits)) 'Falsely flagged path was not requeued.'
    Assert (@($state.ReviewPaths) -contains $long -and @($state.ReviewPaths) -contains 'other.dgn') 'A real review item was dropped.'
}
# 12. A library re-linked under a new id (same folder or same SharePoint library) is not reported as a lost mapping.
& {
    $mappings = @(
        [pscustomobject]@{ Id = 'new-design'; SourceRoot = 'D:\Users\u\org\Design - Documents'; LibraryWebUrl = 'https://t.sharepoint.com/sites/Design/Shared%20Documents' },
        [pscustomobject]@{ Id = 'new-od'; SourceRoot = 'D:\Users\u\OneDrive - org'; LibraryWebUrl = 'https://t-my.sharepoint.com/personal/a/Documents' })
    $prior = @(
        [pscustomobject]@{ Id = 'new-design'; Name = 'Design'; SourceRoot = 'D:\Users\u\org\Design - Documents' },
        [pscustomobject]@{ Id = 'old-design'; Name = 'Design'; SourceRoot = 'D:\Users\u\org\Design - Documents\'; LibraryWebUrl = '' },
        [pscustomobject]@{ Id = 'wrong-place'; Name = 'Design'; SourceRoot = 'D:\Users\u\org\org\Design - Documents'; LibraryWebUrl = 'https://t.sharepoint.com/sites/design/shared documents/' },
        [pscustomobject]@{ Id = 'old-od'; Name = 'OneDrive'; SourceRoot = 'D:\Users\u\OneDrive - org'; LibraryWebUrl = 'https://t-my.sharepoint.com/personal/other/Documents' },
        [pscustomobject]@{ Id = 'gone'; Name = 'Projects'; SourceRoot = 'D:\Users\u\org\Projects - Documents'; LibraryWebUrl = 'https://t.sharepoint.com/sites/Projects/Shared%20Documents' })
    $missing = @(Select-LibraryMissingReports -Prior $prior -Mappings $mappings)
    Assert ($missing.Count -eq 1 -and $missing[0].Id -eq 'gone' -and $missing[0].Status -eq 'MappingMissing') ('Replaced mappings still reported as missing: ' + (@($missing.Id) -join ', '))
}
Remove-Item -LiteralPath $appData -Recurse -Force -ErrorAction SilentlyContinue
'PASS: 12 cloud recovery regression scenarios (no live data changed).'
