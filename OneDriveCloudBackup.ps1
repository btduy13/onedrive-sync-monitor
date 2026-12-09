[CmdletBinding()]
param(
    [string]$ConfigPath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup.json'),
    [string]$StatePath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup-state.json'),
    [string]$StopPath = (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup.stop'),
    [switch]$Setup,
    [switch]$SetupSharePoint,
    [string]$SharePointLibraryUrl = '',
    [string]$SourceRoot = '',
    [string]$TenantId = '',
    [string]$ClientId = '',
    [string]$CertificateThumbprint = '',
    [switch]$Once,
    [switch]$Enable,
    [switch]$Disable,
    [switch]$Backfill,
    [switch]$BaselineAll,
    [switch]$Repair,
    [ValidateSet('Local', 'Cloud')][string]$ResolveWith,
    [switch]$NoAlerts,
    [string[]]$RelativePath = @(),
    [switch]$LoadFunctionsOnly
)

$ErrorActionPreference = 'Stop'

function Get-CloudFileHash {
    param([Parameter(Mandatory = $true)][string]$LiteralPath,
        [ValidateSet('SHA256')][string]$Algorithm = 'SHA256')
    $stream = [IO.File]::Open($LiteralPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    $sha = $null
    try {
        $sha = [Security.Cryptography.SHA256]::Create()
        return [pscustomobject]@{ Hash = ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-', '') }
    }
    finally {
        if ($null -ne $sha) { $sha.Dispose() }
        $stream.Dispose()
    }
}

function Write-CloudLog {
    param([string]$Message)
    $path = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\cloud-backup.log'
    try {
        New-Item -ItemType Directory -Path (Split-Path -Parent $path) -Force | Out-Null
        $line = '{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
        # Parallel transfer workers share this log; retry briefly on a sharing violation.
        for ($attempt = 0; $attempt -lt 5; $attempt++) {
            try { Add-Content -LiteralPath $path -Value $line -Encoding UTF8 -ErrorAction Stop; break }
            catch { Start-Sleep -Milliseconds (40 * ($attempt + 1)) }
        }
    }
    catch { }
}

function Get-CloudConfig {
    if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "Cloud backup is not configured: $ConfigPath" }
    $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
    if (-not $config.SourceRoot -or -not $config.DriveId -or -not $config.TenantId) {
        throw 'Cloud backup config is incomplete.'
    }
    if ($config.AuthMode -eq 'Certificate') {
        if (-not $config.ClientId -or -not $config.CertificateThumbprint) { throw 'Certificate backup config is incomplete.' }
    }
    elseif (-not $config.AuthMode -or $config.AuthMode -eq 'Delegated') {
        if (-not $config.Account) { throw 'Delegated backup config is incomplete.' }
    }
    else { throw 'Unknown cloud backup authentication mode.' }
    $config.SourceRoot = Get-CloudLocalRoot -Config $config
    $configRootIo = if ($config.SourceRoot.Length -ge 248) { ConvertTo-CloudExtendedPath $config.SourceRoot } else { $config.SourceRoot }
    if (-not (Test-Path -LiteralPath $configRootIo -PathType Container)) { throw "Source folder is unavailable: $($config.SourceRoot)" }
    if ($config.TargetType -eq 'SharePoint' -and (-not $config.LibraryWebUrl -or -not $config.SiteId)) {
        throw 'SharePoint target config is incomplete.'
    }
    return $config
}

function Test-CloudAuthCheckDue {
    param($Config, [DateTime]$LastCheckUtc, [DateTime]$NowUtc = [DateTime]::UtcNow)
    return ($Config.AuthMode -eq 'Certificate' -and ($NowUtc - $LastCheckUtc).TotalMinutes -ge 10)
}

function Connect-CloudGraph {
    param($Config, [switch]$Interactive, [switch]$UseCachedAuthentication)
    $runtimePath = Join-Path $PSScriptRoot 'graph-runtime.json'
    if (Test-Path -LiteralPath $runtimePath) {
        $runtime = Get-Content -LiteralPath $runtimePath -Raw | ConvertFrom-Json
        $modulePath = [IO.Path]::GetFullPath([string]$runtime.ManifestPath)
        $expectedRoot = [IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\') + '\'
        $relative = if ($modulePath.StartsWith($expectedRoot, [StringComparison]::OrdinalIgnoreCase)) { $modulePath.Substring($expectedRoot.Length) } else { '' }
        if ($relative -notmatch '^GraphRuntime-[a-f0-9]{16}\\Microsoft\.Graph\.Authentication\\2\.41\.0\\Microsoft\.Graph\.Authentication\.psd1$') {
            throw 'Bundled Graph runtime path is invalid. Run the company installer to repair it.'
        }
        Import-Module $modulePath -ErrorAction Stop
    }
    else { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
    $context = Get-MgContext
    if ($Config.AuthMode -eq 'Certificate') {
        $thumbprint = [string]$Config.CertificateThumbprint
        if ([string]$Config.ClientId -notmatch '^[0-9a-fA-F-]{36}$' -or $thumbprint -notmatch '^[0-9a-fA-F]{40}$') {
            throw 'Certificate app ID or thumbprint is invalid.'
        }
        $cert = Get-Item -LiteralPath ("Cert:\CurrentUser\My\$thumbprint") -ErrorAction Stop
        if (-not $cert.HasPrivateKey -or $cert.NotAfter -le (Get-Date)) {
            throw 'Current Windows user has no valid private key for the configured certificate.'
        }
        if ($null -eq $context -or $context.AuthType -ne 'AppOnly' -or
            $context.ClientId -ine $Config.ClientId -or $context.TenantId -ne $Config.TenantId -or
            ($context.CertificateThumbprint -and $context.CertificateThumbprint -ine $thumbprint)) {
            Connect-MgGraph -ClientId ([string]$Config.ClientId) -TenantId ([string]$Config.TenantId) `
                -CertificateThumbprint $thumbprint -ContextScope Process -NoWelcome -ErrorAction Stop
            $context = Get-MgContext
        }
        if ($null -eq $context -or $context.AuthType -ne 'AppOnly' -or
            $context.ClientId -ine $Config.ClientId -or $context.TenantId -ne $Config.TenantId) {
            throw 'Graph app-only context does not match the configured app and tenant.'
        }
    }
    elseif (-not $Config.AuthMode -or $Config.AuthMode -eq 'Delegated') {
        $requiredScopes = if ($Config.TargetType -eq 'SharePoint') {
            @('Files.ReadWrite.All', 'Sites.Read.All')
        } else { @('Files.ReadWrite') }
        $missingScope = @($requiredScopes | Where-Object { $_ -notin @($context.Scopes) }).Count -gt 0
        if ($null -eq $context -or $context.TenantId -ne $Config.TenantId -or
            $context.Account -ine $Config.Account -or $missingScope) {
            if (-not $Interactive -and -not $UseCachedAuthentication) { throw 'AuthenticationRequired: sign in interactively before starting background sync.' }
            $parameters = @{
                TenantId = [string]$Config.TenantId
                Scopes = $requiredScopes
                ContextScope = 'CurrentUser'
                NoWelcome = $true
                ErrorAction = 'Stop'
            }
            if ($Interactive) { $parameters.UseDeviceAuthentication = $true }
            if ($UseCachedAuthentication -and -not $Interactive) {
                # Device auth may wait forever for input when the cache has expired. Probe in a
                # bounded child process first, then reconnect in this process only if it succeeds.
                $probeJob = Start-Job -ScriptBlock {
                    param($manifest,$tenant,$scopes,$expectedAccount)
                    Import-Module $manifest -ErrorAction Stop
                    Connect-MgGraph -TenantId $tenant -Scopes $scopes -UseDeviceAuthentication -ContextScope CurrentUser -NoWelcome -ClientTimeout 15 -ErrorAction Stop | Out-Null
                    if ((Get-MgContext).Account -ine $expectedAccount) { throw 'Cached account differs from mapping.' }
                } -ArgumentList @($(if ($modulePath) { $modulePath } else { 'Microsoft.Graph.Authentication' }),[string]$Config.TenantId,$requiredScopes,[string]$Config.Account)
                try {
                    if (-not (Wait-Job -Job $probeJob -Timeout 20)) { throw 'AuthenticationRequired: cached Graph sign-in timed out; run foreground authentication.' }
                    Receive-Job -Job $probeJob -ErrorAction Stop | Out-Null
                } catch {
                    if ([string]$_.Exception.Message -like 'AuthenticationRequired:*') { throw }
                    throw ('AuthenticationRequired: cached Graph sign-in is unavailable; run foreground authentication. (' + $_.Exception.Message + ')')
                }
                finally { Stop-Job -Job $probeJob -ErrorAction SilentlyContinue; Remove-Job -Job $probeJob -Force -ErrorAction SilentlyContinue }
                $parameters.UseDeviceAuthentication = $true
                # The cache probe above remains deliberately short. Once it
                # succeeds, a guarded content verification may need longer
                # than 15 seconds for a large company file.
                $parameters.ClientTimeout = 120
            }
            Connect-MgGraph @parameters
            $context = Get-MgContext
        }
        if ($null -eq $context -or $context.Account -ine $Config.Account -or
            $context.TenantId -ne $Config.TenantId -or
            @($requiredScopes | Where-Object { $_ -notin @($context.Scopes) }).Count -gt 0) {
            throw "Graph account or delegated permissions do not match the target. Expected $($Config.Account) with $($requiredScopes -join ', ')."
        }
    }
    else { throw 'Unknown cloud backup authentication mode.' }
    # Get-MgContext reports cached metadata even when the SDK can no longer
    # acquire a token. Verify a real, read-only request before accepting it.
    $probeUri = 'https://graph.microsoft.com/v1.0/me/drive'
    if ($Config.TargetType -eq 'SharePoint') {
        $libraryUri = [Uri]$Config.LibraryWebUrl
        $segments = @([Uri]::UnescapeDataString($libraryUri.AbsolutePath).Trim('/') -split '/')
        if ($libraryUri.Scheme -ne 'https' -or $libraryUri.Host -notlike '*.sharepoint.com' -or
            $segments.Count -lt 3 -or $segments[0] -notin @('sites', 'teams')) {
            throw 'Configured SharePoint library URL is invalid.'
        }
        $sitePath = (@($segments[0..1] | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/')
        $probeUri = 'https://graph.microsoft.com/v1.0/sites/{0}:/{1}' -f $libraryUri.Host, $sitePath
    }
    try {
        $probe = Invoke-CloudGraph -Method GET -Uri $probeUri -MaxAttempts 2
        if (-not $probe.id) { throw 'Graph did not return a site or drive ID.' }
    }
    catch {
        $failureType = $_.Exception.GetType().Name
        $status = Get-CloudResponseStatus $_.Exception
        $detail = if (Test-CloudTransientFailure $_.Exception) { 'Temporary Graph connection failure; the next sync cycle will retry automatically.' }
            elseif ($status -eq 401) { 'AuthenticationRequired: renew the Graph sign-in.' }
            elseif ($status -eq 403) { 'Graph denied access; verify this account or app has access to the mapped site.' }
            else { 'Check sign-in, site access, and network with IT.' }
        throw [InvalidOperationException]::new("Graph read probe failed ($failureType, HTTP $status). $detail", $_.Exception)
    }
}

function Get-SharePointLibraryLocation {
    param([Parameter(Mandatory = $true)][string]$Url)
    $uri = $null
    if (-not [Uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$uri) -or
        $uri.Scheme -ne 'https' -or $uri.Host -notlike '*.sharepoint.com' -or
        $uri.Port -ne 443 -or $uri.UserInfo) {
        throw 'Enter an HTTPS SharePoint document-library URL.'
    }
    $path = [Uri]::UnescapeDataString($uri.AbsolutePath)
    $match = [regex]::Match($path, '^/(sites|teams)/([^/]+)/([^/]+)/Forms/AllItems\.aspx/?$', 'IgnoreCase')
    if (-not $match.Success) { throw 'Expected a document-library AllItems.aspx URL, not a site or file link.' }
    $sitePath = '{0}/{1}' -f $match.Groups[1].Value, $match.Groups[2].Value
    $libraryPath = '{0}/{1}' -f $sitePath, $match.Groups[3].Value
    return [pscustomobject]@{
        Host = $uri.Host
        SitePath = $sitePath
        LibraryPath = $libraryPath
        LibraryWebUrl = ('https://{0}/{1}' -f $uri.Host, $libraryPath)
    }
}

function New-SharePointBackupDraft {
    param([string]$Root, $Location, [string]$TenantId = '', [string]$ClientId = '',
        [string]$CertificateThumbprint = '', $OneDriveAccount = $null)
    $appRequested = [bool]($TenantId -or $ClientId -or $CertificateThumbprint)
    if ($appRequested) {
        $parsedTenant = [guid]::Empty
        $parsedClient = [guid]::Empty
        if (-not [guid]::TryParse($TenantId, [ref]$parsedTenant) -or
            -not [guid]::TryParse($ClientId, [ref]$parsedClient) -or
            $CertificateThumbprint -notmatch '^[0-9a-fA-F]{40}$') {
            throw 'Certificate setup requires a valid tenant ID, app ID, and 40-character certificate thumbprint.'
        }
        return [pscustomobject]@{
            TargetType = 'SharePoint'; AuthMode = 'Certificate'; SourceRoot = $Root
            TenantId = $parsedTenant.ToString(); Account = ('App:' + $parsedClient.ToString())
            ClientId = $parsedClient.ToString(); CertificateThumbprint = $CertificateThumbprint.ToUpperInvariant()
            SiteId = ''; DriveId = ''; LibraryWebUrl = $Location.LibraryWebUrl
            # A newer installer may repair one-sided changes after it has recorded a baseline.
            # It never uses timestamps to choose a winner for an unverified conflict.
            SyncMode = 'BidirectionalRepair'
        }
    }
    if (-not $OneDriveAccount -or -not $OneDriveAccount.ConfiguredTenantId -or -not $OneDriveAccount.UserEmail) {
        throw 'Delegated backup requires a configured OneDrive Business1 account.'
    }
    return [pscustomobject]@{
        TargetType = 'SharePoint'; AuthMode = 'Delegated'; SourceRoot = $Root
        TenantId = [string]$OneDriveAccount.ConfiguredTenantId; Account = [string]$OneDriveAccount.UserEmail
        SiteId = ''; DriveId = ''; LibraryWebUrl = $Location.LibraryWebUrl
        SyncMode = 'BidirectionalRepair'
    }
}

function Resolve-SharePointLibraryDrive {
    param($Location)
    $encodedSitePath = (@($Location.SitePath -split '/' | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/')
    $site = Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/sites/{0}:/{1}' -f $Location.Host, $encodedSitePath)
    if (-not $site.id) { throw 'Graph could not resolve the SharePoint site.' }
    $next = 'https://graph.microsoft.com/v1.0/sites/{0}/drives' -f [Uri]::EscapeDataString([string]$site.id)
    $matches = @()
    while ($next) {
        $page = Invoke-CloudGraph -Method GET -Uri $next
        foreach ($drive in @($page.value)) {
            if (-not $drive.webUrl -or $drive.driveType -ne 'documentLibrary') { continue }
            $driveUri = [Uri]$drive.webUrl
            $drivePath = [Uri]::UnescapeDataString($driveUri.AbsolutePath).TrimEnd('/')
            if ($driveUri.Host -ieq $Location.Host -and $drivePath -ieq ('/' + $Location.LibraryPath)) {
                $matches += $drive
            }
        }
        $next = [string]$page.'@odata.nextLink'
    }
    if ($matches.Count -ne 1) { throw "Expected exactly one document library at $($Location.LibraryWebUrl); found $($matches.Count). No upload target was configured." }
    return [pscustomobject]@{ SiteId = [string]$site.id; DriveId = [string]$matches[0].id; LibraryWebUrl = [string]$matches[0].webUrl }
}

function Invoke-CloudGraph {
    param([string]$Method, [string]$Uri, $Body = $null, [hashtable]$Headers = @{}, [string]$InputFilePath = '',
        [ValidateRange(1,5)][int]$MaxAttempts = 5)
    $args = @{ Method = $Method; Uri = $Uri; OutputType = 'PSObject'; ErrorAction = 'Stop' }
    if ($null -ne $Body) { $args.Body = $Body; $args.ContentType = 'application/json' }
    if ($Headers.Count -gt 0) { $args.Headers = $Headers }
    if ($InputFilePath) { $args.InputFilePath = $InputFilePath; $args.ContentType = 'application/octet-stream' }
    # Retry throttling (429), temporary service errors (503/504) and the token-cache
    # contention that parallel workers can hit, with a growing pause between attempts.
    for ($attempt = 1; ; $attempt++) {
        try { return Invoke-MgGraphRequest @args }
        catch {
            $status = Get-CloudResponseStatus $_.Exception
            $transient = Test-CloudTransientFailure $_.Exception
            if (-not $transient -or $attempt -ge $MaxAttempts) { throw }
            $delay = [Math]::Min(30, 2 * $attempt * $attempt)
            try { $retryAfter = [int]$_.Exception.Response.Headers.RetryAfter.Delta.TotalSeconds; if ($retryAfter -gt 0) { $delay = [Math]::Min(120, $retryAfter) } } catch { }
            Start-Sleep -Seconds $delay
        }
    }
}

function Get-EncodedPath {
    param([string]$RelativePath)
    return (@($RelativePath -split '\\' | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/')
}

function Get-CloudServerPathLength {
    param($Config, [string]$RelativePath)
    # Microsoft counts the decoded path from "sites/..." (no host, no leading slash):
    # a space is one character, not "%20".
    if ([string]::IsNullOrWhiteSpace([string]$Config.LibraryWebUrl)) { return -1 }
    try {
        $basePath = [Uri]::UnescapeDataString(([Uri][string]$Config.LibraryWebUrl).AbsolutePath).Trim('/')
        if ([string]::IsNullOrWhiteSpace($basePath)) { return -1 }
        return ($basePath + '/' + (($RelativePath -split '\\') -join '/')).Length
    }
    catch { return -1 }
}

function Test-CloudServerPathSupported {
    param($Config, [string]$RelativePath)
    $length = Get-CloudServerPathLength -Config $Config -RelativePath $RelativePath
    return $length -lt 0 -or $length -le 400
}

function Get-CloudServerPathLimitMessage {
    param($Config, [string]$RelativePath)
    $length = Get-CloudServerPathLength -Config $Config -RelativePath $RelativePath
    if ($length -lt 0) { return 'Cloud path could not be measured safely.' }
    $over = $length - 400
    return "Cloud path is $length characters and exceeds Microsoft's 400-character SharePoint/OneDrive path limit; shorten a folder or file name in it by at least $over characters."
}

function Get-CloudResponseStatus {
    param($Exception)
    # .NET calls made from PowerShell (HttpWebRequest.GetResponse) arrive wrapped:
    # MethodInvocationException -> WebException. Use the first status in the chain.
    for ($errorItem = $Exception; $null -ne $errorItem; $errorItem = $errorItem.InnerException) {
        $status = $null
        try { $status = $errorItem.ResponseStatusCode } catch { }
        if ($null -eq $status) { try { if ($errorItem.Response) { $status = $errorItem.Response.StatusCode } } catch { } }
        if ($null -ne $status -and [int]$status -ne 0) { return [int]$status }
    }
    return 0
}

function Test-CloudTransientFailure {
    param($Exception)
    if ((Get-CloudResponseStatus $Exception) -in @(408,429,500,502,503,504)) { return $true }
    for ($errorItem = $Exception; $null -ne $errorItem; $errorItem = $errorItem.InnerException) {
        if ($errorItem -is [OperationCanceledException] -or $errorItem -is [TimeoutException] -or
            $errorItem.Message -match 'Persistence check failed|temporarily unavailable|A task was canceled|timed out') { return $true }
    }
    return $false
}

function Test-CloudChunkRetryable {
    param($Exception)
    # Upload-session chunks: retry only a server error or a timeout.
    $status = Get-CloudResponseStatus $Exception
    if ($status -ge 500 -and $status -le 599) { return $true }
    if ($status -ne 0 -and $status -ne 408) { return $false }
    for ($errorItem = $Exception; $null -ne $errorItem; $errorItem = $errorItem.InnerException) {
        if ($errorItem -is [Net.WebException] -and $errorItem.Status -eq [Net.WebExceptionStatus]::Timeout) { return $true }
    }
    return ($status -eq 408 -or (Test-CloudTransientFailure $Exception))
}

function Find-RemoteChildByListing {
    param([string]$DriveId, [string]$ParentId, [string]$Name)
    # SharePoint sometimes answers 404 to a path lookup for an item that its parent's
    # children listing does show. Confirm a 404 by listing the parent and matching the name.
    $uri = 'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/children?$select=id,name&$top=999' -f
        [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString($ParentId)
    $visited = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    for ($page = 0; $uri; $page++) {
        # An incomplete listing is not proof of absence. Never POST based on one.
        if ($page -ge 200 -or -not $visited.Add($uri)) { throw 'Cloud folder listing incomplete; retry required before creating an item.' }
        $result = Invoke-CloudGraph -Method GET -Uri $uri
        $match = @($result.value | Where-Object { [string]::Equals([string]$_.name, $Name, [StringComparison]::OrdinalIgnoreCase) }) | Select-Object -First 1
        if ($match) {
            return Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/items/{1}' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$match.id))
        }
        $uri = [string]$result.'@odata.nextLink'
    }
    return $null
}

function Get-RemoteChildItem {
    param([string]$DriveId, [string]$ParentId, [string]$Name)
    $uri = 'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}:/{2}' -f
        [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString($ParentId), [Uri]::EscapeDataString($Name)
    try { return Invoke-CloudGraph -Method GET -Uri $uri }
    catch {
        if ((Get-CloudResponseStatus $_.Exception) -eq 404) { return Find-RemoteChildByListing -DriveId $DriveId -ParentId $ParentId -Name $Name }
        throw
    }
}

function Get-RemoteItem {
    param([string]$DriveId, [string]$RelativePath)
    if ([string]::IsNullOrWhiteSpace($RelativePath)) {
        return Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/root' -f [Uri]::EscapeDataString($DriveId))
    }
    $encodedPath = Get-EncodedPath -RelativePath $RelativePath
    # Graph path-addressing can reject a missing deep file with BadRequest
    # before it reaches its normal 404 path. Walk by immutable parent IDs for
    # long paths so every request contains only one filename segment.
    if ($encodedPath.Length -ge 200) {
        $current = Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/root' -f [Uri]::EscapeDataString($DriveId))
        foreach ($segment in ($RelativePath -split '\\')) {
            $current = Get-RemoteChildItem -DriveId $DriveId -ParentId ([string]$current.id) -Name $segment
            if ($null -eq $current) { return $null }
        }
        return $current
    }
    $uri = 'https://graph.microsoft.com/v1.0/drives/{0}/root:/{1}' -f
        [Uri]::EscapeDataString($DriveId), $encodedPath
    try { return Invoke-CloudGraph -Method GET -Uri $uri }
    catch {
        if ((Get-CloudResponseStatus $_.Exception) -ne 404) { throw }
    }
    # Path lookups can miss an existing item (see Find-RemoteChildByListing): confirm the 404
    # through the parent folder before treating the item as absent.
    $separator = $RelativePath.LastIndexOf('\')
    $parent = if ($separator -gt 0) { Get-RemoteItem -DriveId $DriveId -RelativePath $RelativePath.Substring(0, $separator) }
        else { Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/root' -f [Uri]::EscapeDataString($DriveId)) }
    if ($null -eq $parent -or $null -eq $parent.folder) { return $null }
    return Find-RemoteChildByListing -DriveId $DriveId -ParentId ([string]$parent.id) -Name $RelativePath.Substring($separator + 1)
}

function Get-CloudQuickXorHash {
    param([Parameter(Mandatory = $true)][string]$LiteralPath)
    # Microsoft's quickXorHash, the content hash OneDrive/SharePoint report for every file.
    # Comparing it avoids downloading the cloud copy just to check whether two files match.
    if (-not ('OdsmQuickXorHash' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.IO;
public sealed class OdsmQuickXorHash : System.Security.Cryptography.HashAlgorithm {
    private const int BitsInLastCell = 32;
    private const byte Shift = 11;
    private const int WidthInBits = 160;
    private ulong[] data;
    private long lengthSoFar;
    private int shiftSoFar;
    public OdsmQuickXorHash() { Initialize(); }
    public override void Initialize() { data = new ulong[(WidthInBits - 1) / 64 + 1]; shiftSoFar = 0; lengthSoFar = 0; }
    public override int HashSize { get { return WidthInBits; } }
    protected override void HashCore(byte[] array, int ibStart, int cbSize) {
        unchecked {
            int currentShift = shiftSoFar;
            int vectorArrayIndex = currentShift / 64;
            int vectorOffset = currentShift % 64;
            int iterations = Math.Min(cbSize, WidthInBits);
            for (int i = 0; i < iterations; i++) {
                bool isLastCell = vectorArrayIndex == data.Length - 1;
                int bitsInVectorCell = isLastCell ? BitsInLastCell : 64;
                if (vectorOffset <= bitsInVectorCell - 8) {
                    for (int j = ibStart + i; j < cbSize + ibStart; j += WidthInBits) data[vectorArrayIndex] ^= (ulong)array[j] << vectorOffset;
                } else {
                    int index1 = vectorArrayIndex;
                    int index2 = isLastCell ? 0 : (vectorArrayIndex + 1);
                    byte low = (byte)(bitsInVectorCell - vectorOffset);
                    byte xoredByte = 0;
                    for (int j = ibStart + i; j < cbSize + ibStart; j += WidthInBits) xoredByte ^= array[j];
                    data[index1] ^= (ulong)xoredByte << vectorOffset;
                    data[index2] ^= (ulong)xoredByte >> low;
                }
                vectorOffset += Shift;
                while (vectorOffset >= bitsInVectorCell) {
                    vectorArrayIndex = isLastCell ? 0 : vectorArrayIndex + 1;
                    vectorOffset -= bitsInVectorCell;
                }
            }
            shiftSoFar = (shiftSoFar + Shift * (cbSize % WidthInBits)) % WidthInBits;
        }
        lengthSoFar += cbSize;
    }
    protected override byte[] HashFinal() {
        byte[] rgb = new byte[(WidthInBits - 1) / 8 + 1];
        for (int i = 0; i < data.Length - 1; i++) Buffer.BlockCopy(BitConverter.GetBytes(data[i]), 0, rgb, i * 8, 8);
        Buffer.BlockCopy(BitConverter.GetBytes(data[data.Length - 1]), 0, rgb, (data.Length - 1) * 8, rgb.Length - (data.Length - 1) * 8);
        byte[] lengthBytes = BitConverter.GetBytes(lengthSoFar);
        for (int i = 0; i < lengthBytes.Length; i++) rgb[(WidthInBits / 8) - lengthBytes.Length + i] ^= lengthBytes[i];
        return rgb;
    }
    public static string OfFile(string path) {
        using (var hash = new OdsmQuickXorHash())
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 1 << 20)) {
            return Convert.ToBase64String(hash.ComputeHash(stream));
        }
    }
}
'@
    }
    return [OdsmQuickXorHash]::OfFile($LiteralPath)
}

function Test-RemoteMatchesLocal {
    param([string]$DriveId, $RemoteItem, [string]$LocalPath)
    $localItem = Get-CloudLocalFileItemIfPresent -LiteralPath $LocalPath
    if ($null -eq $localItem) { throw 'Local file disappeared while cloud content was checked; retry required.' }
    if ($localItem.PSIsContainer) { throw 'Local path is a folder.' }
    $localLength = [long]$localItem.Length
    if ([long]$RemoteItem.size -ne [long]$localLength) { return $false }
    # Equal-length empty files have identical content. Avoid a Graph content
    # request for transient Windows/OneDrive-created zero-byte placeholders.
    if ($localLength -eq 0) { return $true }
    # Fast path: compare the content hash OneDrive/SharePoint already reports. No download,
    # so multi-GB files no longer overflow buffers or time out.
    $remoteQuickXor = $null
    try { $remoteQuickXor = [string]$RemoteItem.file.hashes.quickXorHash } catch { }
    if (-not [string]::IsNullOrWhiteSpace($remoteQuickXor)) {
        return (Get-CloudQuickXorHash -LiteralPath $LocalPath) -ceq $remoteQuickXor
    }
    $temporary = Join-Path $env:TEMP ('OneDriveCloudCompare-' + [guid]::NewGuid().ToString('N'))
    try {
        # Graph writes a temporary readback file. Reject only when the local
        # staging volume cannot safely hold it, not because the file exceeds
        # the 250 MB single-request upload limit (large uploads use sessions).
        $tempDrive = New-Object IO.DriveInfo ([IO.Path]::GetPathRoot([IO.Path]::GetFullPath($temporary)))
        if ($tempDrive.AvailableFreeSpace -lt ($localLength + 512MB)) {
            throw 'Insufficient temporary disk space to verify the cloud file; retry when space is available.'
        }
        $uri = 'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/content' -f
            [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$RemoteItem.id)
        Invoke-MgGraphRequest -Method GET -Uri $uri -OutputFilePath $temporary -ErrorAction Stop | Out-Null
        $localHash = (Get-CloudFileHash -LiteralPath $LocalPath -Algorithm SHA256).Hash
        $remoteHash = (Get-CloudFileHash -LiteralPath $temporary -Algorithm SHA256).Hash
        return $localHash -eq $remoteHash
    }
    finally { if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force } }
}

function Test-CloudConflictCopyName {
    param([string]$RelativePath, [string]$ComputerName = $env:COMPUTERNAME)
    # The OneDrive app keeps both versions of a conflicting file by renaming the local one to
    # "<name>-<COMPUTER>.<ext>", then "<name>-<COMPUTER>-2.<ext>" and so on.
    if ([string]::IsNullOrWhiteSpace($ComputerName) -or [string]::IsNullOrWhiteSpace($RelativePath)) { return $false }
    $leaf = $RelativePath.Substring($RelativePath.LastIndexOf('\') + 1)
    $dot = $leaf.LastIndexOf('.')
    $stem = if ($dot -gt 0) { $leaf.Substring(0, $dot) } else { $leaf }
    return $stem -imatch ('^.+-' + [regex]::Escape($ComputerName) + '(-\d+)?$')
}

function Assert-CloudUploadedName {
    param([string]$DriveId, $Uploaded, [string]$ExpectedName, [string]$ParentId)
    # Graph can store a new upload under another name ("file 1.ext") instead of failing on a
    # name conflict. That item is a duplicate made by this call: remove it and send the path to review.
    if ($null -eq $Uploaded -or -not $Uploaded.id) { return }
    $name = [string]$Uploaded.name
    $parent = ''
    try { $parent = [string]$Uploaded.parentReference.id } catch { }
    $nameMatches = [string]::IsNullOrEmpty($name) -or $name -ieq $ExpectedName
    $parentMatches = [string]::IsNullOrEmpty($parent) -or [string]::IsNullOrEmpty($ParentId) -or $parent -eq $ParentId
    if ($nameMatches -and $parentMatches) { return }
    $removal = 'removed'
    try {
        $null = Invoke-CloudGraph -Method DELETE -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/items/{1}' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$Uploaded.id))
    }
    catch { $removal = "not removed ($($_.Exception.Message))" }
    throw "Cloud stored the upload under a different name ('$name' instead of '$ExpectedName'); the duplicate was $removal. Manual conflict review required."
}

function Ensure-RemoteFolder {
    param([string]$DriveId, [string]$RelativeFolder)
    $root = Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/root' -f [Uri]::EscapeDataString($DriveId))
    $parentId = [string]$root.id
    if (-not $RelativeFolder) { return $parentId }
    $current = ''
    foreach ($segment in ($RelativeFolder -split '\\')) {
        $current = if ($current) { "$current\$segment" } else { $segment }
        $existing = Get-RemoteChildItem -DriveId $DriveId -ParentId $parentId -Name $segment
        if ($null -ne $existing) {
            if ($null -eq $existing.folder) { throw "Cloud path is not a folder: $current" }
            $parentId = [string]$existing.id
            continue
        }
        $uri = 'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/children' -f
            [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString($parentId)
        $body = @{ name = $segment; folder = @{}; '@microsoft.graph.conflictBehavior' = 'fail' } | ConvertTo-Json -Depth 4
        try { $created = Invoke-CloudGraph -Method POST -Uri $uri -Body $body }
        catch {
            # The OneDrive app may create the same folder between the lookup and the POST.
            if ((Get-CloudResponseStatus $_.Exception) -ne 409) { throw }
            $created = $null
            for ($lookup = 0; $lookup -lt 3; $lookup++) {
                if ($lookup -gt 0) { Start-Sleep -Seconds $lookup }
                # Bypass the path endpoint after a conflict: it can still return
                # stale 404s. Resolve the exact child name under the same parent ID.
                $created = Find-RemoteChildByListing -DriveId $DriveId -ParentId $parentId -Name $segment
                if ($null -ne $created) { break }
            }
            if ($null -eq $created) {
                throw "Cloud folder conflict unresolved: $current. Graph returned 409 but the same parent listing cannot find this name; manual conflict review required."
            }
        }
        if ($null -eq $created.folder -or -not $created.id) { throw "Cloud path is not a verified folder: $current; manual conflict review required." }
        $parentId = [string]$created.id
    }
    return $parentId
}

function Send-CloudChunk {
    param([string]$UploadUrl, [byte[]]$Buffer, [int]$Count, [long]$Offset, [long]$Total)
    $request = [Net.HttpWebRequest]::Create($UploadUrl)
    $request.Method = 'PUT'
    $request.ContentType = 'application/octet-stream'
    $request.ContentLength = $Count
    $request.Timeout = 120000
    $request.Headers['Content-Range'] = 'bytes {0}-{1}/{2}' -f $Offset, ($Offset + $Count - 1), $Total
    $stream = $request.GetRequestStream()
    try { $stream.Write($Buffer, 0, $Count) }
    finally { $stream.Dispose() }
    $response = $request.GetResponse()
    try {
        $reader = New-Object IO.StreamReader($response.GetResponseStream())
        try { return ($reader.ReadToEnd() | ConvertFrom-Json) }
        finally { $reader.Dispose() }
    }
    finally { $response.Dispose() }
}

function Send-CloudFile {
    param([string]$DriveId, [string]$RelativePath, [string]$LocalPath, $RemoteItem, [switch]$ForceUploadSession, [switch]$CreateOnly)
    if($CreateOnly -and $null -ne $RemoteItem){throw 'Create-only upload cannot replace a cloud item.'}
    $parent = Split-Path -Parent $RelativePath
    # Only a new item is addressed through its parent folder. An update goes to the
    # existing item ID, so it does not need one Graph lookup per folder level.
    $parentId = if ($null -eq $RemoteItem) { Ensure-RemoteFolder -DriveId $DriveId -RelativeFolder $parent } else { '' }
    $leaf = Split-Path -Leaf $RelativePath
    $contentUri = if ($null -ne $RemoteItem) {
        'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/content' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$RemoteItem.id)
    }
    else {
        # A file created in the cloud since the remote lookup must not be silently replaced.
        'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}:/{2}:/content?@microsoft.graph.conflictBehavior=fail' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString($parentId), [Uri]::EscapeDataString($leaf)
    }
    $localItem = Get-CloudLocalFileItemIfPresent -LiteralPath $LocalPath
    if ($null -eq $localItem) { throw 'Local file disappeared before upload; retry required.' }
    if ($localItem.PSIsContainer) { throw 'Local path is a folder.' }
    $length = [long]$localItem.Length
    if ($CreateOnly -and $length -eq 0) {
        # An upload session has no byte range to commit for an empty file.
        # Create the empty driveItem atomically with fail-on-conflict instead.
        $createUri = 'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/children' -f
            [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString($parentId)
        $createBody = @{name=$leaf;file=@{};'@microsoft.graph.conflictBehavior'='fail'} | ConvertTo-Json -Depth 4
        $created = Invoke-CloudGraph -Method POST -Uri $createUri -Body $createBody
        if (-not $created.id -or $null -eq $created.file -or [long]$created.size -ne 0) {
            throw 'Empty cloud file creation could not be verified.'
        }
        Assert-CloudUploadedName -DriveId $DriveId -Uploaded $created -ExpectedName $leaf -ParentId $parentId
        return $created
    }
    if ($length -le 250MB -and -not $ForceUploadSession -and -not $CreateOnly) {
        $headers = @{}
        if ($null -ne $RemoteItem) { $headers['If-Match'] = [string]$RemoteItem.eTag }
        $uploaded = Invoke-CloudGraph -Method PUT -Uri $contentUri -InputFilePath $LocalPath -Headers $headers
        if ($null -eq $RemoteItem) { Assert-CloudUploadedName -DriveId $DriveId -Uploaded $uploaded -ExpectedName $leaf -ParentId $parentId }
        return $uploaded
    }

    # An empty body avoids a SharePoint 400 response observed when specifying uploadable
    # item fields. Without them the conflict behaviour is the service default, so a new
    # item's stored name is verified after the upload completes.
    $body = $null
    $headers = @{}
    if ($null -ne $RemoteItem) { $headers['If-Match'] = [string]$RemoteItem.eTag }
    $sessionUri = if ($null -ne $RemoteItem) {
        'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/createUploadSession' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$RemoteItem.id)
    }
    else {
        'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}:/{2}:/createUploadSession' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString($parentId), [Uri]::EscapeDataString((Split-Path -Leaf $RelativePath))
    }
    $session = Invoke-CloudGraph -Method POST -Uri $sessionUri -Body $body -Headers $headers
    if (-not $session.uploadUrl) { throw 'Graph did not return an upload URL.' }
    $file = [IO.File]::Open($LocalPath, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        $buffer = New-Object byte[] (10MB)
        $offset = [long]0
        $response = $null
        while ($offset -lt $length) {
            $count = $file.Read($buffer, 0, [int][Math]::Min($buffer.Length, $length - $offset))
            if ($count -le 0) { throw 'Unexpected end of local file during upload.' }
            # A 5xx or timeout on one chunk is retried at the same byte range (3 tries in all);
            # anything else, such as the 409 "OneDrive is uploading it" case, fails at once.
            for ($chunkAttempt = 1; ; $chunkAttempt++) {
                try {
                    $response = Send-CloudChunk -UploadUrl ([string]$session.uploadUrl) -Buffer $buffer -Count $count -Offset $offset -Total $length
                    break
                }
                catch {
                    if ($chunkAttempt -ge 3 -or -not (Test-CloudChunkRetryable $_.Exception)) { throw }
                    Write-CloudLog "WARN upload chunk at byte $offset of $RelativePath failed (attempt $chunkAttempt of 3); retrying: $($_.Exception.Message)"
                    Start-Sleep -Seconds (5 * $chunkAttempt)
                }
            }
            $offset += $count
        }
        if (-not $response.id) { throw 'Cloud upload did not return a completed file.' }
        # The session request sets no conflictBehavior (see above), so a new name is not
        # guaranteed to fail on a conflict. Check what the service actually stored.
        if ($null -eq $RemoteItem) { Assert-CloudUploadedName -DriveId $DriveId -Uploaded $response -ExpectedName $leaf -ParentId $parentId }
        return $response
    }
    finally { $file.Dispose() }
}

function Get-CloudJsonSerializer {
    if (-not $script:CloudJsonSerializer) {
        Add-Type -AssemblyName System.Web.Extensions
        $serializer = New-Object Web.Script.Serialization.JavaScriptSerializer
        $serializer.MaxJsonLength = [int]::MaxValue
        $serializer.RecursionLimit = 64
        $script:CloudJsonSerializer = $serializer
    }
    return $script:CloudJsonSerializer
}

function Read-CloudStateDocument {
    param([Parameter(Mandatory = $true)][string]$Path)
    # File.Replace makes state publication atomic, but Windows can briefly hold
    # the destination exclusively during replacement. A short retry prevents a
    # reader (dashboard, watcher, or repair loop) from treating that as failure.
    $text = $null
    $lastReadError = $null
    for($attempt = 0; $attempt -lt 8; $attempt++) {
        try { $text = [IO.File]::ReadAllText($Path); break }
        catch [IO.IOException] {
            $lastReadError = $_.Exception
            Start-Sleep -Milliseconds (40 * ($attempt + 1))
        }
    }
    if ($null -eq $text) { throw $lastReadError }
    # JavaScriptSerializer gives plain dictionaries: for a 30,000-file state about half
    # the memory of ConvertFrom-Json objects and three times faster to load. Entries
    # keep dot access ($entry.ETag) because PowerShell reads dictionary keys as members.
    $raw = (Get-CloudJsonSerializer).DeserializeObject($text)
    if ($raw -isnot [Collections.IDictionary]) { throw [FormatException]::new("State file is not a JSON object: $Path") }
    return $raw
}

function Read-CloudState {
    param([string]$Path = $StatePath)
    # Keep Hashtable's JSON object shape, but make path comparisons ordinal.
    # Generic Dictionary serializes incorrectly in Windows PowerShell 5.1 for a
    # large state file, producing an unusable multi-hundred-MB JSON document.
    $files = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $reviewReasons = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $handoffSince = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $unsyncedSince = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $state = @{ Files = $files; HandoffSince = $handoffSince; UnsyncedSince = $unsyncedSince; PendingPaths = @(); ReviewPaths = @(); ReviewReasons = $reviewReasons; WatcherOverflow = $false; Initialized = $false; LastCycleUtc = ''; LastSuccessfulCycleUtc = ''; LastFailure = ''; LastDeliveredFailure = ''; LastTransferUtc = ''; LastTransferAction = ''; LastTransferPath = ''; LastEveningSweepUtc = ''; TransferDay = ''; PushedToday = 0; PulledToday = 0; RemoteDeltaLink = ''; RemoteDeltaNextLink = ''; SkippedStateEntries = 0 }
    if (-not (Test-Path -LiteralPath $Path)) { return $state }
    $raw = $null
    try { $raw = Read-CloudStateDocument -Path $Path }
    catch [IO.IOException] { throw }
    catch [UnauthorizedAccessException] { throw }
    catch {
        # The file was read but is not a JSON object (for example zero-filled after a
        # power cut). Use the copy Write-CloudJsonFile kept before its last replace;
        # a file that cannot be read at all is not replaced by an older copy.
        $parseFailure = $_
        $lastGood = $Path + '.last-good'
        if (-not (Test-Path -LiteralPath $lastGood -PathType Leaf)) { throw }
        try { $raw = Read-CloudStateDocument -Path $lastGood } catch { throw $parseFailure }
        Write-CloudLog "WARN state file $Path is unreadable ($($parseFailure.Exception.Message)); loaded the previous copy $lastGood instead."
        # Put the good copy back now, so the next save does not turn the damaged file into
        # the only fallback. The damaged file is kept as <name>.corrupt for diagnosis.
        try {
            Copy-Item -LiteralPath $Path -Destination ($Path + '.corrupt') -Force -ErrorAction Stop
            Copy-Item -LiteralPath $lastGood -Destination $Path -Force -ErrorAction Stop
        } catch { Write-CloudLog "WARN could not restore $Path from ${lastGood}: $($_.Exception.Message)" }
    }
    if ($raw.Files) {
        foreach ($property in $raw.Files.GetEnumerator()) {
            # A state key longer than the Windows extended-path ceiling cannot
            # be addressed reliably by the local or Graph path APIs. Ignore only that stale
            # baseline entry; native OneDrive remains responsible for the file.
            $name = [string]$property.Key
            if ($name -and $name.Length -le 32000) { $null = $state.Files[$name] = $property.Value }
            else { $state.SkippedStateEntries++ }
        }
    }
    if ($raw.PendingPaths) { $state.PendingPaths = @($raw.PendingPaths) }
    if ($raw.ReviewPaths) { $state.ReviewPaths = @($raw.ReviewPaths) }
    if ($raw.ReviewReasons) {
        foreach ($property in $raw.ReviewReasons.GetEnumerator()) {
            $name = [string]$property.Key
            if ($name -and $name.Length -le 32000) { $null = $state.ReviewReasons[$name] = [string]$property.Value }
            else { $state.SkippedStateEntries++ }
        }
    }
    if ($raw.HandoffSince) {
        foreach ($property in $raw.HandoffSince.GetEnumerator()) { if ($property.Key) { $null = $state.HandoffSince[[string]$property.Key] = [string]$property.Value } }
    }
    if ($raw.UnsyncedSince) {
        foreach ($property in $raw.UnsyncedSince.GetEnumerator()) { if ($property.Key) { $null = $state.UnsyncedSince[[string]$property.Key] = [string]$property.Value } }
    }
    if ($null -ne $raw.WatcherOverflow) { $state.WatcherOverflow = [bool]$raw.WatcherOverflow }
    if ($raw.LastCycleUtc) { $state.LastCycleUtc = [string]$raw.LastCycleUtc }
    if ($raw.LastSuccessfulCycleUtc) { $state.LastSuccessfulCycleUtc = [string]$raw.LastSuccessfulCycleUtc }
    if ($null -ne $raw.Initialized) { $state.Initialized = [bool]$raw.Initialized }
    if ($raw.LastFailure) { $state.LastFailure = [string]$raw.LastFailure }
    if ($raw.LastDeliveredFailure) { $state.LastDeliveredFailure = [string]$raw.LastDeliveredFailure }
    if ($raw.LastTransferUtc) { $state.LastTransferUtc = [string]$raw.LastTransferUtc }
    if ($raw.LastTransferAction) { $state.LastTransferAction = [string]$raw.LastTransferAction }
    if ($raw.LastTransferPath) { $state.LastTransferPath = [string]$raw.LastTransferPath }
    if ($raw.TransferDay) { $state.TransferDay = [string]$raw.TransferDay }
    if ($raw.LastEveningSweepUtc) { $state.LastEveningSweepUtc = [string]$raw.LastEveningSweepUtc }
    if ($null -ne $raw.PushedToday) { $state.PushedToday = [int]$raw.PushedToday }
    if ($null -ne $raw.PulledToday) { $state.PulledToday = [int]$raw.PulledToday }
    if ($raw.LastAlertAttemptUtc) { $state.LastAlertAttemptUtc = [string]$raw.LastAlertAttemptUtc }
    if ($raw.RemoteDeltaLink) { $state.RemoteDeltaLink = [string]$raw.RemoteDeltaLink }
    if ($raw.RemoteDeltaNextLink) { $state.RemoteDeltaNextLink = [string]$raw.RemoteDeltaNextLink }
    return $state
}

function Initialize-CloudJsonWriter {
    if ('OdsmJsonWriter' -as [type]) { return }
    # Streams JSON straight to the file. ConvertTo-Json built the whole document in memory
    # first, which cost about 170 MB of temporary memory per save of a 30,000-file state.
    Add-Type -ReferencedAssemblies ([psobject].Assembly.Location) -TypeDefinition @'
using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Management.Automation;
public static class OdsmJsonWriter {
    public static void WriteFile(string path, object value, int depth) {
        using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536))
        using (var writer = new StreamWriter(stream, new System.Text.UTF8Encoding(false), 65536)) {
            Write(writer, value, depth);
            // Reach the disk before the file replaces the live state: after a power cut an
            // unflushed file can survive as zeros under the state file's name.
            writer.Flush();
            stream.Flush(true);
        }
    }
    static void Write(TextWriter w, object value, int depth) {
        var ps = value as PSObject;
        if (ps != null) {
            if (ps.BaseObject is PSCustomObject) {
                if (depth < 0) { WriteString(w, ps.ToString()); return; }
                w.Write('{'); bool first = true;
                foreach (var property in ps.Properties) {
                    if (!first) w.Write(','); first = false;
                    WriteString(w, property.Name); w.Write(':');
                    object item; try { item = property.Value; } catch { item = null; }
                    Write(w, item, depth - 1);
                }
                w.Write('}'); return;
            }
            value = ps.BaseObject;
        }
        if (value == null || value is DBNull) { w.Write("null"); return; }
        if (value is string) { WriteString(w, (string)value); return; }
        if (value is char) { WriteString(w, value.ToString()); return; }
        if (value is bool) { w.Write((bool)value ? "true" : "false"); return; }
        if (value is Enum) { w.Write(Convert.ToInt64(value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture)); return; }
        if (value is double || value is float) {
            double d = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            if (double.IsNaN(d) || double.IsInfinity(d)) { w.Write("null"); return; }
            w.Write(d.ToString("R", CultureInfo.InvariantCulture)); return;
        }
        if (value is int || value is long || value is short || value is byte || value is sbyte || value is uint || value is ulong || value is ushort || value is decimal) {
            w.Write(Convert.ToString(value, CultureInfo.InvariantCulture)); return;
        }
        if (value is DateTime) { WriteString(w, ((DateTime)value).ToString("o", CultureInfo.InvariantCulture)); return; }
        if (value is DateTimeOffset) { WriteString(w, ((DateTimeOffset)value).ToString("o", CultureInfo.InvariantCulture)); return; }
        if (depth < 0) { WriteString(w, value.ToString()); return; }
        var dictionary = value as IDictionary;
        if (dictionary != null) {
            w.Write('{'); bool first = true;
            foreach (DictionaryEntry entry in dictionary) {
                if (!first) w.Write(','); first = false;
                WriteString(w, Convert.ToString(entry.Key, CultureInfo.InvariantCulture)); w.Write(':');
                Write(w, entry.Value, depth - 1);
            }
            w.Write('}'); return;
        }
        var list = value as IEnumerable;
        if (list != null) {
            w.Write('['); bool first = true;
            foreach (var item in list) { if (!first) w.Write(','); first = false; Write(w, item, depth - 1); }
            w.Write(']'); return;
        }
        // Anything else: its public properties, as ConvertTo-Json does.
        Write(w, ToCustom(value), depth);
    }
    static PSObject ToCustom(object value) {
        var result = new PSObject();
        foreach (var property in new PSObject(value).Properties) {
            object item; try { item = property.Value; } catch { item = null; }
            result.Properties.Add(new PSNoteProperty(property.Name, item));
        }
        return result;
    }
    static void WriteString(TextWriter w, string text) {
        w.Write('"');
        foreach (char c in text) {
            switch (c) {
                case '"': w.Write("\\\""); break;
                case '\\': w.Write("\\\\"); break;
                case '\n': w.Write("\\n"); break;
                case '\r': w.Write("\\r"); break;
                case '\t': w.Write("\\t"); break;
                case '\b': w.Write("\\b"); break;
                case '\f': w.Write("\\f"); break;
                default:
                    // Control characters and the JavaScript line separators U+2028/U+2029 are escaped.
                    if (c < ' ' || c == (char)0x2028 || c == (char)0x2029) w.Write("\\u" + ((int)c).ToString("x4", CultureInfo.InvariantCulture));
                    else w.Write(c);
                    break;
            }
        }
        w.Write('"');
    }
}
'@
}

function Write-CloudJsonFile {
    param($Value, [Parameter(Mandatory = $true)][string]$Path, [int]$Depth = 8, [switch]$Stream)
    # Multiple UI, watcher, and repair actions can save the same state file.
    # A shared *.tmp name lets one writer move another writer's partial data.
    # Use a unique sibling file and File.Replace so readers only see a complete
    # JSON document and writers never fail merely because the destination exists.
    $parent = Split-Path -Parent $Path
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
    $temporary = Join-Path $parent ('.' + [IO.Path]::GetFileName($Path) + '.' + [guid]::NewGuid().ToString('N') + '.tmp')
    # Windows PowerShell/.NET Framework requires a non-empty backup path for
    # File.Replace, unlike newer runtimes which accept $null. The replaced file is
    # kept as <name>.last-good: Read-CloudState falls back to it if a power cut
    # leaves the live file unreadable.
    $backup = $Path + '.last-good'
    # Compact JSON: PowerShell 5.1 indentation made a 29,000-file state 35 MB (71% spaces);
    # compact output is about 10 MB and serializes twice as fast.
    # -Stream writes straight to the file (large state files); other files keep ConvertTo-Json.
    if ($Stream) { Initialize-CloudJsonWriter; $payload = $null } else { $payload = $Value | ConvertTo-Json -Depth $Depth -Compress }
    try {
        if ($Stream) { [OdsmJsonWriter]::WriteFile($temporary, $Value, $Depth) }
        else {
            # Flush to disk before the replace; an unflushed file can survive a power cut as zeros.
            $bytes = (New-Object Text.UTF8Encoding($false)).GetBytes([string]$payload)
            $file = New-Object IO.FileStream($temporary, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
            try { $file.Write($bytes, 0, $bytes.Length); $file.Flush($true) }
            finally { $file.Dispose() }
        }
        for($attempt = 0; $attempt -lt 5; $attempt++) {
            if([IO.File]::Exists($Path)) {
                try {
                    [IO.File]::Replace($temporary, $Path, $backup, $true)
                    return
                } catch [IO.FileNotFoundException] {
                    # The destination disappeared between the existence check and Replace.
                } catch [IO.IOException] {
                    Start-Sleep -Milliseconds (80 * ($attempt + 1))
                    continue
                }
            }
            try {
                [IO.File]::Move($temporary, $Path)
                return
            } catch [IO.IOException] {
                # A concurrent writer created the destination first; retry via Replace.
                Start-Sleep -Milliseconds (80 * ($attempt + 1))
            }
        }
        # A last overwrite is preferable to leaving an old state forever, but it
        # still copies a fully written temporary file rather than partial JSON.
        [IO.File]::Copy($temporary, $Path, $true)
    } finally {
        Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue
    }
}

function Save-CloudState {
    param($State, [string]$Path = $StatePath)
    Write-CloudJsonFile -Value $State -Path $Path -Depth 8 -Stream
}

function Test-LocalContentPresent {
    param($Item)
    # Reading these placeholders can hydrate a 400 GB SharePoint library unexpectedly.
    $cloudOnlyFlags = 0x00001000 -bor 0x00040000 -bor 0x00400000
    return (([int]$Item.Attributes -band $cloudOnlyFlags) -eq 0 -and [string]::IsNullOrWhiteSpace([string]$Item.LinkType))
}

function Get-CloudLocalFileItemIfPresent {
    param([Parameter(Mandatory = $true)][string]$LiteralPath)
    # A watcher event can arrive just before an application or OneDrive removes
    # the item.  Treat only a disappearing file as absent so the repair logic
    # can safely reconcile it, while preserving access-denied and other real
    # filesystem errors for diagnosis.
    $lastTransient = $null
    for($attempt = 0; $attempt -lt 3; $attempt++) {
        try {
            return Get-Item -LiteralPath $LiteralPath -Force -ErrorAction Stop
        }
        catch [System.Management.Automation.ItemNotFoundException] { return $null }
        catch [System.IO.FileNotFoundException] { return $null }
        catch [System.IO.DirectoryNotFoundException] { return $null }
        catch [System.IO.IOException] {
            $lastTransient = $_.Exception
            # Do not mistake a file that genuinely vanished for an access
            # failure; otherwise retain real IO errors for diagnosis.
            if(-not (Test-Path -LiteralPath $LiteralPath)) { return $null }
            if($attempt -lt 2) { Start-Sleep -Milliseconds (75 * ($attempt + 1)); continue }
        }
    }
    throw $lastTransient
}

function Get-CloudLocalSignature {
    param($Item)
    return '{0}|{1}' -f $Item.Length, $Item.LastWriteTimeUtc.Ticks
}

function Get-CloudLocalChange {
    param($Item, $Previous)
    $signature = Get-CloudLocalSignature -Item $Item
    $hash = ''
    $changed = $true
    if ($null -ne $Previous -and -not [string]::IsNullOrWhiteSpace([string]$Previous.ContentHash)) {
        $hash = (Get-CloudFileHash -LiteralPath $Item.FullName -Algorithm SHA256).Hash
        $changed = $hash -ne [string]$Previous.ContentHash
    }
    return [pscustomobject]@{ Signature = $signature; ContentHash = $hash; Changed = $changed }
}

function ConvertTo-CloudExtendedPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    if ($Path.StartsWith('\\?\')) { return $Path }
    if ($Path.StartsWith('\\')) { return '\\?\UNC\' + $Path.TrimStart('\') }
    return '\\?\' + $Path
}

function ConvertFrom-CloudExtendedPath {
    param([Parameter(Mandatory = $true)][string]$Path)
    if ($Path.StartsWith('\\?\UNC\', [StringComparison]::OrdinalIgnoreCase)) { return '\\' + $Path.Substring(8) }
    if ($Path.StartsWith('\\?\')) { return $Path.Substring(4) }
    return $Path
}

function Normalize-CloudLocalRoot {
    param([Parameter(Mandatory = $true)][string]$Path)
    $normal = ConvertFrom-CloudExtendedPath $Path
    if (-not [IO.Path]::IsPathRooted($normal)) { $normal = [IO.Path]::GetFullPath($normal) }
    $driveRoot = [IO.Path]::GetPathRoot($normal)
    if ($driveRoot -and $normal.Length -gt $driveRoot.Length) { return $normal.TrimEnd('\') }
    return $normal
}

function Get-CloudLocalRoot {
    param($Config)
    return Normalize-CloudLocalRoot ([string]$Config.SourceRoot)
}

function Get-CloudLocalRelativePath {
    param($Config, [Parameter(Mandatory = $true)][string]$FullPath)
    $root = Get-CloudLocalRoot -Config $Config
    $normal = ConvertFrom-CloudExtendedPath $FullPath
    if (-not $normal.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Local path escaped the configured source.' }
    return $normal.Substring($root.Length).TrimStart('\')
}

function Resolve-CloudLocalFilePath {
    param($Config, [Parameter(Mandatory = $true)][string]$RelativePath)
    $relative = $RelativePath.Replace('/', '\')
    if ([string]::IsNullOrWhiteSpace($relative) -or [IO.Path]::IsPathRooted($relative) -or
        $relative -match '(^|\\)\.\.?(\\|$)') {
        throw "Unsafe relative path: $RelativePath"
    }
    foreach ($segment in ($relative -split '\\')) {
        if ([string]::IsNullOrWhiteSpace($segment) -or $segment.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0) {
            throw "Unsafe path segment: $RelativePath"
        }
    }
    $root = Get-CloudLocalRoot -Config $Config
    # Relative segments were validated above, so string composition avoids the
    # legacy 260-character GetFullPath limit in Windows PowerShell 5.1.
    $full = $root + '\' + $relative
    if ($full.Length -ge 248) { return ConvertTo-CloudExtendedPath $full }
    return $full
}

function Confirm-CloudLocalParentPath {
    param($Config, [Parameter(Mandatory = $true)][string]$FullPath, [switch]$Create)
    $root = Get-CloudLocalRoot -Config $Config
    $normalFull = ConvertFrom-CloudExtendedPath $FullPath
    $separator = $normalFull.LastIndexOf('\')
    if ($separator -lt $root.Length) { throw 'Local destination parent is unavailable.' }
    $parent = $normalFull.Substring(0, $separator)
    # A file may legitimately be stored directly in the configured root. Only
    # reject a parent outside that root; do not require a child directory.
    if (-not $parent.Equals($root, [StringComparison]::OrdinalIgnoreCase) -and -not $parent.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Local destination escaped the configured source.' }
    $rootItem = Get-Item -LiteralPath $root -Force
    if (-not [string]::IsNullOrWhiteSpace([string]$rootItem.LinkType)) { throw 'Configured source root is a linked path.' }
    $current = $root
    $suffix = $parent.Substring($root.Length).TrimStart('\')
    foreach ($segment in @($suffix -split '\\' | Where-Object { $_ })) {
        $current = $current + '\' + $segment
        $currentIo = if ($current.Length -ge 248) { ConvertTo-CloudExtendedPath $current } else { $current }
        if (Test-Path -LiteralPath $currentIo) {
            $item = Get-Item -LiteralPath $currentIo -Force
            if (-not $item.PSIsContainer -or -not [string]::IsNullOrWhiteSpace([string]$item.LinkType)) {
                throw "Unsafe local destination parent: $current"
            }
        }
        elseif ($Create) {
            New-Item -ItemType Directory -Path $currentIo -Force -ErrorAction Stop | Out-Null
        }
        else { throw "Local destination parent is missing: $current" }
    }
}

function Save-CloudRemoteContent {
    param([string]$DriveId, $RemoteItem, [string]$LocalPath)
    if (-not $RemoteItem.id) { throw 'Cloud file has no item ID.' }
    # Stream from the item's pre-authenticated download URL straight to disk. Graph SDK
    # downloads are buffered in memory and fail above 2 GB.
    $item = Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/items/{1}' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$RemoteItem.id))
    $downloadUrl = [string]$item.'@microsoft.graph.downloadUrl'
    if ([string]::IsNullOrWhiteSpace($downloadUrl)) {
        $uri = 'https://graph.microsoft.com/v1.0/drives/{0}/items/{1}/content' -f [Uri]::EscapeDataString($DriveId), [Uri]::EscapeDataString([string]$RemoteItem.id)
        Invoke-MgGraphRequest -Method GET -Uri $uri -OutputFilePath $LocalPath -ErrorAction Stop | Out-Null
        return
    }
    $request = [Net.HttpWebRequest]::Create($downloadUrl)
    $request.Method = 'GET'
    $request.Timeout = 120000
    $request.ReadWriteTimeout = 300000
    $response = $request.GetResponse()
    try {
        $source = $response.GetResponseStream()
        $target = New-Object IO.FileStream($LocalPath, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None, 1MB)
        try { $source.CopyTo($target, 4MB) } finally { $target.Dispose(); $source.Dispose() }
    } finally { $response.Dispose() }
    $remoteQuickXor = $null
    try { $remoteQuickXor = [string]$RemoteItem.file.hashes.quickXorHash } catch { }
    if ($remoteQuickXor -and (Get-CloudQuickXorHash -LiteralPath $LocalPath) -cne $remoteQuickXor) {
        throw 'Downloaded content does not match the cloud content hash; retry required.'
    }
}

function Save-CloudPrePullBackup {
    param([Parameter(Mandatory = $true)][string]$BackupPath, [Parameter(Mandatory = $true)][string]$RelativePath)
    # A manual "keep cloud" overwrites a local file that may hold unsynced work. Move the
    # previous copy to a dated recovery folder; if that fails, leave it beside the file.
    if (-not (Test-Path -LiteralPath $BackupPath -PathType Leaf)) { return }
    $recoveryPath = ''
    try {
        $recoveryRoot = Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\recovery'
        $recoveryPath = ConvertTo-CloudExtendedPath ($recoveryRoot + '\' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '\' + $RelativePath.Replace('/', '\'))
        [void][IO.Directory]::CreateDirectory($recoveryPath.Substring(0, $recoveryPath.LastIndexOf('\')))
        [IO.File]::Move($BackupPath, $recoveryPath)
        Write-CloudLog "RECOVERY previous local copy of $RelativePath saved to $(ConvertFrom-CloudExtendedPath $recoveryPath)"
    }
    catch {
        Write-CloudLog "WARN could not move the previous local copy of $RelativePath to $(if ($recoveryPath) { ConvertFrom-CloudExtendedPath $recoveryPath } else { 'the recovery folder' }); it was left at $(ConvertFrom-CloudExtendedPath $BackupPath): $($_.Exception.Message)"
    }
}

function Invoke-CloudPullFile {
    param($Config, [string]$RelativePath, $RemoteItem, [string]$ExpectedSignature = '', [switch]$ReplaceCloudOnly,
        # Manual "keep cloud": keep the replaced local file in the recovery folder instead of deleting it.
        [switch]$KeepLocalBackup)
    if ($null -eq $RemoteItem -or $null -eq $RemoteItem.file) { throw 'Cloud item is not a downloadable file.' }
    $fullPath = Resolve-CloudLocalFilePath -Config $Config -RelativePath $RelativePath
    Confirm-CloudLocalParentPath -Config $Config -FullPath $fullPath -Create
    $existing = $null; $cloudOnlyExisting = $false
    if (Test-Path -LiteralPath $fullPath -PathType Container) { throw 'Local destination is a folder.' }
    if (Test-Path -LiteralPath $fullPath -PathType Leaf) {
        $existing = Get-Item -LiteralPath $fullPath -Force
        if (-not (Test-LocalContentPresent -Item $existing)) {
            if (-not $ReplaceCloudOnly) { throw 'Local destination is a cloud-only or linked item.' }
            $cloudOnlyExisting = $true
        }
        if ($ExpectedSignature -and (Get-CloudLocalSignature -Item $existing) -ne $ExpectedSignature) {
            throw 'Local file changed while a cloud download was being prepared.'
        }
    }
    # Split-Path/Join-Path treat the extended-length \\?\ prefix as a PSDrive
    # and fail with a null "drive" for company paths beyond MAX_PATH.
    # The work files add about 64 characters to the parent path, so they always use the
    # extended-length form: a 196-247 character parent would otherwise pass MAX_PATH.
    $parentPath = ConvertTo-CloudExtendedPath ($fullPath.Substring(0, $fullPath.LastIndexOf('\')))
    $temporary = $parentPath + '\' + '.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.partial'
    $backup = $parentPath + '\' + '.onedrive-sync-monitor-' + [guid]::NewGuid().ToString('N') + '.prepull-backup'
    try {
        Save-CloudRemoteContent -DriveId ([string]$Config.DriveId) -RemoteItem $RemoteItem -LocalPath $temporary
        $remoteNow = Get-RemoteItem -DriveId ([string]$Config.DriveId) -RelativePath $RelativePath
        if (-not $remoteNow -or $remoteNow.id -ne $RemoteItem.id -or $remoteNow.eTag -ne $RemoteItem.eTag) {
            throw 'Cloud file changed during download; retry required.'
        }
        if (-not (Test-Path -LiteralPath $temporary -PathType Leaf)) { throw 'Cloud download did not create a local temporary file.' }
        if ($null -ne $RemoteItem.size -and [long](Get-Item -LiteralPath $temporary).Length -ne [long]$RemoteItem.size) {
            throw 'Downloaded cloud file length did not match Graph metadata.'
        }
        if ($null -ne $existing) {
            $current = Get-Item -LiteralPath $fullPath -Force
            if ($cloudOnlyExisting) {
                if (-not $ReplaceCloudOnly -or (Test-LocalContentPresent -Item $current)) { throw 'Local item changed while the cloud download was in progress.' }
                Remove-Item -LiteralPath $fullPath -Force -ErrorAction Stop
                [IO.File]::Move($temporary, $fullPath)
            }
            else {
                if (-not (Test-LocalContentPresent -Item $current) -or
                    ($ExpectedSignature -and (Get-CloudLocalSignature -Item $current) -ne $ExpectedSignature)) {
                    throw 'Local file changed while the cloud download was in progress.'
                }
                [IO.File]::Replace($temporary, $fullPath, $backup)
                # An automatic pull only replaces a local file whose content hash equals the
                # verified baseline, so its previous copy is already in the cloud history.
                if ($KeepLocalBackup) { Save-CloudPrePullBackup -BackupPath $backup -RelativePath $RelativePath }
                elseif (Test-Path -LiteralPath $backup) { Remove-Item -LiteralPath $backup -Force -ErrorAction Stop }
            }
        }
        else {
            [IO.File]::Move($temporary, $fullPath)
        }
        return Get-Item -LiteralPath $fullPath -Force
    }
    finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
    }
}

function New-CloudFileStateEntry {
    param([string]$Signature, $RemoteItem, [string]$ContentHash = '')
    return @{ BaselineVersion = 2; Verified = $true; Signature = $Signature
        ETag = if ($null -ne $RemoteItem) { [string]$RemoteItem.eTag } else { '' }
        RemoteId = if ($null -ne $RemoteItem) { [string]$RemoteItem.id } else { '' }; ContentHash = $ContentHash }
}

function Test-CloudVerifiedBaseline {
    param($Entry)
    return ($null -ne $Entry -and [bool]$Entry.Verified -and [int]$Entry.BaselineVersion -ge 2 -and
        -not [string]::IsNullOrWhiteSpace([string]$Entry.Signature) -and
        -not [string]::IsNullOrWhiteSpace([string]$Entry.ETag) -and
        -not [string]::IsNullOrWhiteSpace([string]$Entry.ContentHash))
}

function Invoke-CloudPathRepair {
    param($Config, [Parameter(Mandatory = $true)][string]$RelativePath, $RemoteItem = $null, [switch]$RemoteItemProvided,
        [ValidateSet('Local', 'Cloud')][string]$ResolveWith, [switch]$AutoCreateIfRemoteMissing, [switch]$RestoreKnownCloudOnly,
        # The OneDrive app reports this file in sync: a newer cloud version is OneDrive's to download.
        # Writing it here as well would race OneDrive, so report it as deferred instead.
        [switch]$DeferCloudDownload,
        # Parallel workers: start from the caller's baseline entry and return the new entry
        # instead of rewriting the whole state file; the caller saves once per batch.
        [switch]$NoStateSave, $KnownEntry = $null)
    $deferred = 0
    if ($NoStateSave) {
        $workerFiles = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
        if ($null -ne $KnownEntry) { $workerFiles[$RelativePath] = $KnownEntry }
        $state = @{ Files = $workerFiles; ReviewPaths = @(); ReviewReasons = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase) }
    }
    else { $state = Read-CloudState }
    $errors = New-Object 'System.Collections.Generic.List[string]'
    $pushed = 0; $pulled = 0; $adopted = 0
    try {
        if (-not (Test-CloudServerPathSupported -Config $Config -RelativePath $RelativePath)) {
            throw (Get-CloudServerPathLimitMessage -Config $Config -RelativePath $RelativePath)
        }
        $fullPath = Resolve-CloudLocalFilePath -Config $Config -RelativePath $RelativePath
        Confirm-CloudLocalParentPath -Config $Config -FullPath $fullPath
        $local = $null; $cloudOnly = $false
        $candidate = Get-CloudLocalFileItemIfPresent -LiteralPath $fullPath
        if ($null -ne $candidate -and $candidate.PSIsContainer) { throw 'Local path is a folder.' }
        if ($null -ne $candidate) {
            if (-not (Test-LocalContentPresent -Item $candidate)) {
                if (-not $RestoreKnownCloudOnly) { throw 'Local item is cloud-only or linked; native OneDrive must hydrate it.' }
                $cloudOnly = $true
            }
            else { $local = $candidate }
        }
        if (-not $RemoteItemProvided) { $RemoteItem = Get-RemoteItem -DriveId ([string]$Config.DriveId) -RelativePath $RelativePath }
        if ($null -ne $RemoteItem -and $null -eq $RemoteItem.file) { throw 'Cloud path is a folder.' }
        $previousRaw = $state.Files[$RelativePath]
        # Entries from the previous one-way uploader did not prove local/cloud content equality.
        # Do not treat those historical ETag/signature pairs as authority to overwrite either side.
        $previous = if (Test-CloudVerifiedBaseline -Entry $previousRaw) { $previousRaw } else { $null }
        if ($cloudOnly) {
            if ($null -eq $previous) { throw 'Cloud-only file has no verified baseline; it will not be restored automatically.' }
            if ($null -eq $RemoteItem) { throw 'Cloud-only local file has no downloadable cloud version.' }
            $downloaded = Invoke-CloudPullFile -Config $Config -RelativePath $RelativePath -RemoteItem $RemoteItem -ReplaceCloudOnly
            $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature -Item $downloaded) -RemoteItem $RemoteItem -ContentHash ((Get-CloudFileHash -LiteralPath $downloaded.FullName -Algorithm SHA256).Hash)
            $pulled++
            Write-CloudLog "RESTORED-CLOUD-ONLY $RelativePath"
        }
        elseif ($ResolveWith -eq 'Local') {
            if ($null -eq $local) { throw 'Manual local resolution requires a locally available file.' }
            $beforeHash = (Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash
            $uploaded = Send-CloudFile -DriveId ([string]$Config.DriveId) -RelativePath $RelativePath -LocalPath $fullPath -RemoteItem $RemoteItem
            $afterFile = Get-Item -LiteralPath $fullPath -Force
            $afterHash = (Get-CloudFileHash -LiteralPath $afterFile.FullName -Algorithm SHA256).Hash
            if ($beforeHash -ne $afterHash) { throw 'Local file changed during the manual cloud upload; the outcome needs review.' }
            $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature -Item $afterFile) -RemoteItem $uploaded -ContentHash $afterHash
            $pushed++
            Write-CloudLog "MANUAL-PUSHED $RelativePath"
        }
        elseif ($ResolveWith -eq 'Cloud') {
            if ($null -eq $RemoteItem) { throw 'Manual cloud resolution requires a downloadable cloud file.' }
            $expectedSignature = if ($null -ne $local) { Get-CloudLocalSignature -Item $local } else { '' }
            $downloaded = Invoke-CloudPullFile -Config $Config -RelativePath $RelativePath -RemoteItem $RemoteItem -ExpectedSignature $expectedSignature -KeepLocalBackup
            $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature -Item $downloaded) -RemoteItem $RemoteItem -ContentHash ((Get-CloudFileHash -LiteralPath $downloaded.FullName -Algorithm SHA256).Hash)
            $pulled++
            Write-CloudLog "MANUAL-PULLED $RelativePath"
        }
        elseif ($null -eq $previous) {
            if ($null -ne $local -and $null -ne $RemoteItem) {
                if (-not (Test-RemoteMatchesLocal -DriveId ([string]$Config.DriveId) -RemoteItem $RemoteItem -LocalPath $fullPath)) {
                    throw 'Local and cloud versions have no verified common baseline; manual conflict review required.'
                }
                $hash = (Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash
                $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature $local) -RemoteItem $RemoteItem -ContentHash $hash
                $adopted++
            }
            elseif ($null -ne $local -and $AutoCreateIfRemoteMissing) {
                # OneDrive uploads its own conflict copies; creating one here races it into "-2" copies.
                if (Test-CloudConflictCopyName -RelativePath $RelativePath) { throw 'OneDrive conflict copy is not uploaded by the supervisor; compare it with the original and keep one.' }
                $beforeHash=(Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash
                $uploaded=$null; $uploadFailure=$null
                try {$uploaded=Send-CloudFile -DriveId ([string]$Config.DriveId) -RelativePath $RelativePath -LocalPath $fullPath -RemoteItem $null -CreateOnly}
                catch {$uploadFailure=$_}
                if($uploaded -and $uploaded.id){
                    # Graph stamps a new item with the upload time, and OneDrive then copies that
                    # date back onto the local file. Keep the file's own modified date instead.
                    try{
                        $stamp=(Get-Item -LiteralPath $fullPath -Force).LastWriteTimeUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'")
                        $body=@{fileSystemInfo=@{lastModifiedDateTime=$stamp}} | ConvertTo-Json -Depth 3
                        $null=Invoke-CloudGraph -Method PATCH -Uri ('https://graph.microsoft.com/v1.0/drives/{0}/items/{1}' -f [Uri]::EscapeDataString([string]$Config.DriveId),[Uri]::EscapeDataString([string]$uploaded.id)) -Body $body
                    }catch{Write-CloudLog "WARN could not keep modified date for $RelativePath`: $($_.Exception.Message)"}
                }
                $afterHash=(Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash
                if($beforeHash -ne $afterHash){throw 'Local file changed during create-only upload; review the cloud result.'}
                $remoteNow=Get-RemoteItem -DriveId ([string]$Config.DriveId) -RelativePath $RelativePath
                if(-not $remoteNow){
                    # 409 with nothing readable yet: another client (usually the OneDrive app
                    # itself) is creating the same name. Retry later rather than report a raw error.
                    if($uploadFailure -and (Get-CloudResponseStatus $uploadFailure.Exception) -eq 409){throw 'Cloud name is being created by another client (OneDrive is uploading it); retry later.'}
                    if($uploadFailure){throw $uploadFailure}
                    throw 'New cloud file could not be read back.'
                }
                if($uploaded -and $remoteNow.id -ne $uploaded.id){throw 'Cloud item changed during create-only upload; review required.'}
                if(-not(Test-RemoteMatchesLocal -DriveId ([string]$Config.DriveId) -RemoteItem $remoteNow -LocalPath $fullPath)){
                    if($uploadFailure){throw 'Cloud file appeared during create-only upload with different content; manual conflict review required.'}
                    throw 'New cloud file could not be read back as the same content.'
                }
                $state.Files[$RelativePath]=New-CloudFileStateEntry -Signature (Get-CloudLocalSignature (Get-Item -LiteralPath $fullPath -Force)) -RemoteItem $remoteNow -ContentHash $afterHash
                if($uploaded){$pushed++; Write-CloudLog "CREATED $RelativePath"}
                else{$adopted++; Write-CloudLog "ADOPTED-RACE $RelativePath"}
            }
            elseif ($null -ne $local) { throw 'Local-only file has no verified baseline; use an explicit migration review before upload.' }
            elseif ($null -ne $RemoteItem) { throw 'Cloud-only file has no verified baseline; use OneDrive or an explicit restore review before download.' }
        }
        elseif ($null -eq $local -and $null -eq $RemoteItem) {
            $state.Files.Remove($RelativePath)
            $adopted++
        }
        elseif ($null -eq $local) {
            if ([string]$previous.ETag -eq [string]$RemoteItem.eTag) { throw 'Local file was deleted independently; it will not be recreated automatically.' }
            throw 'Local deletion conflicts with a cloud change; manual conflict review required.'
        }
        elseif ($null -eq $RemoteItem) {
            if ([string]::IsNullOrWhiteSpace([string]$previous.ETag)) { throw 'Cloud file is absent without a verified baseline.' }
            throw 'Cloud file was deleted independently; it will not be recreated automatically.'
        }
        else {
            $localChange = Get-CloudLocalChange -Item $local -Previous $previous
            $remoteChanged = [string]$previous.ETag -ne [string]$RemoteItem.eTag
            if (-not $localChange.Changed -and -not $remoteChanged) {
                if ($localChange.Signature -ne [string]$previous.Signature) {
                    $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature $localChange.Signature -RemoteItem $RemoteItem -ContentHash ([string]$previous.ContentHash)
                }
            }
            elseif ($localChange.Changed -and -not $remoteChanged) {
                $beforeHash = if ($localChange.ContentHash) { $localChange.ContentHash } else { (Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash }
                $uploaded = Send-CloudFile -DriveId ([string]$Config.DriveId) -RelativePath $RelativePath -LocalPath $fullPath -RemoteItem $RemoteItem
                $afterHash = (Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash
                if ($beforeHash -ne $afterHash) {
                    # The cloud already holds the uploaded version: record its eTag with a
                    # 'retry' signature so the next pass re-uploads instead of reporting a false conflict.
                    $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature 'retry' -RemoteItem $uploaded -ContentHash $beforeHash
                    throw 'Local file changed during cloud upload; retry required.'
                }
                $signature = Get-CloudLocalSignature (Get-Item -LiteralPath $fullPath -Force)
                $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature $signature -RemoteItem $uploaded -ContentHash $afterHash
                $pushed++
                Write-CloudLog "PUSHED $RelativePath"
            }
            elseif (-not $localChange.Changed -and $remoteChanged) {
                if (Test-RemoteMatchesLocal -DriveId ([string]$Config.DriveId) -RemoteItem $RemoteItem -LocalPath $fullPath) {
                    $hash = if ($localChange.ContentHash) { $localChange.ContentHash } else { (Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash }
                    $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature $localChange.Signature -RemoteItem $RemoteItem -ContentHash $hash
                    $adopted++
                }
                elseif ($DeferCloudDownload) {
                    $deferred++
                    Write-CloudLog "DEFERRED-TO-ONEDRIVE $RelativePath"
                }
                else {
                    $downloaded = Invoke-CloudPullFile -Config $Config -RelativePath $RelativePath -RemoteItem $RemoteItem -ExpectedSignature $localChange.Signature
                    $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature (Get-CloudLocalSignature $downloaded) -RemoteItem $RemoteItem -ContentHash ((Get-CloudFileHash -LiteralPath $downloaded.FullName -Algorithm SHA256).Hash)
                    $pulled++
                    Write-CloudLog "PULLED $RelativePath"
                }
            }
            elseif (Test-RemoteMatchesLocal -DriveId ([string]$Config.DriveId) -RemoteItem $RemoteItem -LocalPath $fullPath) {
                $hash = if ($localChange.ContentHash) { $localChange.ContentHash } else { (Get-CloudFileHash -LiteralPath $fullPath -Algorithm SHA256).Hash }
                $state.Files[$RelativePath] = New-CloudFileStateEntry -Signature $localChange.Signature -RemoteItem $RemoteItem -ContentHash $hash
                $adopted++
            }
            else { throw 'Local and cloud versions both changed; manual conflict review required.' }
        }
    }
    catch {
        $message = "$RelativePath`: $($_.Exception.Message)"
        $errors.Add($message)
        Write-CloudLog "ERROR $message"
    }
    if (-not $NoStateSave) {
        if($errors.Count -eq 0 -and $state.ReviewPaths -contains $RelativePath){
            $state.ReviewPaths=@($state.ReviewPaths | Where-Object {$_ -ne $RelativePath})
            $state.ReviewReasons.Remove($RelativePath) | Out-Null
        }
        Save-CloudState -State $state
    }
    return [pscustomobject]@{ Pushed = $pushed; Pulled = $pulled; Adopted = $adopted; Deferred = $deferred; Failed = $errors.Count; Errors = @($errors)
        Path = $RelativePath; FileTracked = $state.Files.ContainsKey($RelativePath); FileEntry = $state.Files[$RelativePath] }
}

function Test-CloudBidirectionalRepairEnabled {
    param($Config)
    return [string]$Config.SyncMode -eq 'BidirectionalRepair'
}

function Get-CloudDeltaRelativePath {
    # IdIndex: a hashtable the caller keeps for one delta pass; the RemoteId index is built in it on first use.
    param($Config, $State, $Item, [hashtable]$IdIndex = $null)
    $parentPath = [Uri]::UnescapeDataString([string]$Item.parentReference.path)
    $marker = $parentPath.IndexOf('root:', [StringComparison]::OrdinalIgnoreCase)
    if ($marker -ge 0 -and $Item.name) {
        $parent = $parentPath.Substring($marker + 5).TrimStart('/')
        $relative = if ($parent) { ($parent.Replace('/', '\').TrimEnd('\') + '\' + [string]$Item.name) } else { [string]$Item.name }
        try { [void](Resolve-CloudLocalFilePath -Config $Config -RelativePath $relative); return $relative } catch { Write-CloudLog "WARN ignored unsafe Graph delta path: $relative"; return '' }
    }
    if ($Item.id) {
        if ($null -ne $IdIndex) {
            # Graph delta items carry no parentReference.path, so nearly every item lands
            # here. Index the state by RemoteId once per delta pass instead of scanning it
            # per item. The first path in key order wins, as the scan below does.
            if ($null -eq $IdIndex.ById) {
                $byId = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
                foreach ($path in @($State.Files.Keys)) {
                    $remoteId = [string]$State.Files[$path].RemoteId
                    if ($remoteId -and -not $byId.ContainsKey($remoteId)) { $byId[$remoteId] = [string]$path }
                }
                $IdIndex.ById = $byId
            }
            $found = $null
            if ($IdIndex.ById.TryGetValue([string]$Item.id, [ref]$found)) { return $found }
            return ''
        }
        foreach ($path in @($State.Files.Keys)) {
            if ([string]$State.Files[$path].RemoteId -eq [string]$Item.id) { return [string]$path }
        }
    }
    return ''
}

function Get-CloudRemoteChangedPaths {
    param($Config, [int]$MaxPages = 10, $State = $null)
    # A caller that already holds the state passes it in, so a large state is not loaded twice.
    $state = if ($null -ne $State) { $State } else { Read-CloudState }
    $freshDelta = 'https://graph.microsoft.com/v1.0/drives/{0}/root/delta?$select=id,name,eTag,size,file,folder,deleted,parentReference,lastModifiedDateTime' -f [Uri]::EscapeDataString([string]$Config.DriveId)
    $fromSavedLink = [bool]($state.RemoteDeltaNextLink -or $state.RemoteDeltaLink)
    $next = if ($state.RemoteDeltaNextLink) { [string]$state.RemoteDeltaNextLink } elseif ($state.RemoteDeltaLink) { [string]$state.RemoteDeltaLink } else { $freshDelta }
    $changed = [ordered]@{}
    $idIndex = @{}
    for ($pageNumber = 0; $next -and $pageNumber -lt $MaxPages; $pageNumber++) {
        try { $page = Invoke-CloudGraph -Method GET -Uri $next }
        catch {
            # An expired saved delta link answers 410 Gone (resyncRequired) forever. Drop the
            # saved links and start once from a fresh delta; that pass only queues files whose
            # eTag differs from the verified baseline. A failing fresh request still throws.
            $status = Get-CloudResponseStatus $_.Exception
            if (-not $fromSavedLink -or -not ($status -in @(400, 404, 410) -or
                ("$($_.Exception.Message) $($_.ErrorDetails)" -match 'resyncRequired|Gone'))) { throw }
            Write-CloudLog "WARN saved cloud delta link was rejected (HTTP $status); restarting the cloud change scan from a fresh delta: $($_.Exception.Message)"
            $fromSavedLink = $false
            $state.RemoteDeltaNextLink = ''
            $state.RemoteDeltaLink = ''
            $next = $freshDelta
            $page = Invoke-CloudGraph -Method GET -Uri $next
        }
        $fromSavedLink = $false
        foreach ($item in @($page.value)) {
            # Ignore folders and only process known paths. Initial delta must never hydrate or bulk-copy a library.
            $isDeleted = $null -ne $item.PSObject.Properties['deleted']
            if ($null -eq $item.file -and -not $isDeleted) { continue }
            $relative = Get-CloudDeltaRelativePath -Config $Config -State $state -Item $item -IdIndex $idIndex
            if (-not $relative -or -not $state.Files.ContainsKey($relative)) { continue }
            # The first delta pass lists every file in the drive. Queue only real changes: a
            # deletion, or a cloud version (eTag) different from the verified baseline.
            $known = $state.Files[$relative]
            if (-not $isDeleted -and $item.eTag -and $known -and [string]$known.ETag -eq [string]$item.eTag) { continue }
            $changed[$relative] = $true
        }
        $next = [string]$page.'@odata.nextLink'
        if ($next) { $state.RemoteDeltaNextLink = $next }
        else {
            $state.RemoteDeltaNextLink = ''
            $state.RemoteDeltaLink = [string]$page.'@odata.deltaLink'
        }
    }
    # Persist pending paths together with the cursor: a crash must not lose remote changes.
    # Append only new paths; Select-Object -Unique is quadratic on a long queue.
    if ($changed.Count) {
        $queued = New-Object 'System.Collections.Generic.HashSet[string]' ([string[]]@($state.PendingPaths), [StringComparer]::OrdinalIgnoreCase)
        $state.PendingPaths = @(@($state.PendingPaths) + @($changed.Keys | Where-Object { $queued.Add([string]$_) }))
    }
    Save-CloudState -State $state
    return @($changed.Keys)
}

function Get-CloudReconciliationPaths {
    param($Config, $State, [switch]$KnownOnly)
    $observed = @{}
    foreach ($file in (Get-LocalFiles -Root $Config.SourceRoot)) {
        $relative = Get-CloudLocalRelativePath -Config $Config -FullPath $file.FullName
        $observed[$relative] = $true
        $signature = '{0}|{1}' -f $file.Length, $file.LastWriteTimeUtc.Ticks
        $previous = $State.Files[$relative]
        if ($null -eq $previous) {
            if (-not $KnownOnly) { $relative }
            continue
        }
        if ($previous.Signature -ne $signature -or -not $previous.ETag) { $relative }
    }
    if ($KnownOnly) {
        foreach ($relative in @($State.Files.Keys)) {
            if ($observed.ContainsKey($relative)) { continue }
            try {
                $fullPath = Resolve-CloudLocalFilePath -Config $Config -RelativePath ([string]$relative)
                # A local cloud-only placeholder is deliberately not treated as deletion; it must not be hydrated.
                if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) { [string]$relative }
            }
            catch { Write-CloudLog "WARN ignored unsafe local state path during reconciliation: $relative" }
        }
    }
}

function Get-LocalFiles {
    param([string]$Root)
    $stack = New-Object 'System.Collections.Generic.Stack[string]'
    $rootNormal = ConvertFrom-CloudExtendedPath $Root
    $rootIo = if($rootNormal.Length -ge 248){ConvertTo-CloudExtendedPath $rootNormal}else{$rootNormal}
    $stack.Push($rootIo)
    while ($stack.Count -gt 0) {
        $directory = $stack.Pop()
        foreach ($item in (Get-ChildItem -LiteralPath $directory -Force -ErrorAction Stop)) {
            if ($item.PSIsContainer) {
                # OneDrive Files On-Demand directories are reparse points with no LinkType.
                # Skip actual junctions and symbolic links so they cannot escape the source tree.
                if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -eq 0 -or
                    [string]::IsNullOrWhiteSpace([string]$item.LinkType)) { $stack.Push($item.FullName) }
                continue
            }
            if (-not (Test-LocalContentPresent -Item $item)) { continue }
            if ($item.Name.StartsWith('~$') -or $item.Name.EndsWith('.tmp')) { continue }
            $item
        }
    }
}

function Invoke-CloudScan {
    param($Config, [switch]$Backfill, [string[]]$RelativePaths = $null)
    $state = Read-CloudState
    $changed = 0
    $adopted = 0
    $failures = New-Object 'System.Collections.Generic.List[string]'
    $targeted = $null -ne $RelativePaths
    $files = if ($targeted) {
        foreach ($relativePath in $RelativePaths) {
            $fullPath = Resolve-CloudLocalFilePath -Config $Config -RelativePath $relativePath
            # Reject junction/symlink ancestors, including directory events.
            Confirm-CloudLocalParentPath -Config $Config -FullPath $fullPath
            if (Test-Path -LiteralPath $fullPath -PathType Container) {
                Get-LocalFiles -Root $fullPath
                continue
            }
            if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) { continue }
            $item = Get-Item -LiteralPath $fullPath -Force
            if (-not (Test-LocalContentPresent -Item $item)) { continue }
            if ($item.Name.StartsWith('~$') -or $item.Name.EndsWith('.tmp')) { continue }
            $item
        }
    }
    else { Get-LocalFiles -Root $Config.SourceRoot }
    foreach ($file in $files) {
        $relative = Get-CloudLocalRelativePath -Config $Config -FullPath $file.FullName
        if (-not (Test-CloudServerPathSupported -Config $Config -RelativePath $relative)) {
            $failures.Add(('{0}: {1}' -f $relative,(Get-CloudServerPathLimitMessage -Config $Config -RelativePath $relative)))
            continue
        }
        $signature = '{0}|{1}' -f $file.Length, $file.LastWriteTimeUtc.Ticks
        $previous = $state.Files[$relative]
        if ($null -ne $previous -and $previous.Signature -eq $signature -and
            ((-not $Backfill -and -not $targeted) -or -not [string]::IsNullOrWhiteSpace([string]$previous.ETag))) { continue }
        try {
            $remote = Get-RemoteItem -DriveId ([string]$Config.DriveId) -RelativePath $relative
            if ($null -ne $remote -and $null -eq $remote.file) { throw 'Cloud path is a folder.' }
            if ($targeted -and $null -eq $previous -and $null -ne $remote) {
                # Without a known base, timestamps cannot prove overwrite safety.
                    if (Test-RemoteMatchesLocal -DriveId ([string]$Config.DriveId) -RemoteItem $remote -LocalPath $file.FullName) {
                        $state.Files[$relative] = @{ Signature = $signature; ETag = [string]$remote.eTag }
                        $adopted++
                        continue
                    }
                    throw 'Cloud file has no verified common baseline; manual conflict review required.'
            }
            if (-not $targeted -and $null -eq $previous -and ($null -ne $remote -or -not $Backfill)) {
                # First scan records the folder without uploading its existing contents.
                $etag = if ($null -ne $remote) { [string]$remote.eTag } else { '' }
                $state.Files[$relative] = @{ Signature = $signature; ETag = $etag }
                $adopted++
                continue
            }
            if ($null -ne $previous -and $null -ne $remote -and $previous.ETag -ne [string]$remote.eTag) {
                if (Test-RemoteMatchesLocal -DriveId ([string]$Config.DriveId) -RemoteItem $remote -LocalPath $file.FullName) {
                    $state.Files[$relative] = @{ Signature = $signature; ETag = [string]$remote.eTag }
                    $adopted++
                    continue
                }
                throw 'Cloud file changed independently; manual conflict review required.'
            }
            if ($null -ne $previous -and $null -eq $remote -and $previous.ETag) {
                throw 'Cloud file was deleted independently; manual conflict review required.'
            }
            $beforeHash = (Get-CloudFileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
            $uploaded = Send-CloudFile -DriveId ([string]$Config.DriveId) -RelativePath $relative -LocalPath $file.FullName -RemoteItem $remote
            $afterHash = (Get-CloudFileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
            $savedSignature = if ($beforeHash -eq $afterHash) { $signature } else { 'retry' }
            $state.Files[$relative] = @{ Signature = $savedSignature; ETag = [string]$uploaded.eTag }
            $changed++
            Write-CloudLog "UPLOADED $relative"
            Save-CloudState -State $state
            if ($beforeHash -ne $afterHash) { throw 'Local file changed during upload; retry required.' }
        }
        catch {
            $message = "$relative`: $($_.Exception.Message)"
            $failures.Add($message)
            Write-CloudLog "ERROR $message"
        }
    }
    if (-not $targeted) { $state.Initialized = $true }
    Save-CloudState -State $state
    return [pscustomobject]@{ Uploaded = $changed; Adopted = $adopted; Failed = $failures.Count; Errors = @($failures) }
}

function Send-CloudStatus {
    param($Config, $Result, [string]$MonitorPath = (Join-Path $PSScriptRoot 'OneDriveSyncMonitor.ps1'))
    $cloudStatePath = $StatePath
    $state = Read-CloudState -Path $cloudStatePath
    $failure = if ($Result.Failed -gt 0) { (@($Result.Errors) -join '; ') } else { '' }
    $mustSend = ($failure -and $failure -ne $state.LastDeliveredFailure) -or
        (-not $failure -and -not [string]::IsNullOrWhiteSpace($state.LastDeliveredFailure))
    $state.LastFailure = $failure
    $lastAttempt = [DateTime]::MinValue
    if ($failure -and [DateTime]::TryParse([string]$state.LastAlertAttemptUtc, [ref]$lastAttempt) -and
        ([DateTime]::UtcNow - $lastAttempt.ToUniversalTime()).TotalMinutes -lt 60) { $mustSend = $false }
    if (-not $mustSend) { Save-CloudState -State $state -Path $cloudStatePath; return }

    if (-not (Test-Path -LiteralPath $monitorPath)) { Save-CloudState -State $state -Path $cloudStatePath; return }
    $state.LastAlertAttemptUtc = [DateTime]::UtcNow.ToString('o')
    try {
        . $monitorPath -LoadFunctionsOnly -ConfigPath (Join-Path $env:LOCALAPPDATA 'OneDriveSyncMonitor\config.json')
        $monitorConfig = Get-MonitorConfig
        $status = if ($failure) { 'Critical' } else { 'Healthy' }
        $message = if ($failure) { "Cloud backup failed: $failure" } else { 'Cloud backup has recovered.' }
        $resultForAlert = [pscustomobject]@{
            Status = $status
            Computer = [string]$monitorConfig.ComputerName
            TimestampUtc = [DateTime]::UtcNow.ToString('o')
            TimestampLocal = [DateTimeOffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz')
            Text = "OneDrive cloud backup | $message"
            Issues = @([pscustomobject]@{ Code = 'CloudBackup.Failure'; Severity = $status; Account = $Config.Account; Message = $message })
            Accounts = @()
        }
        if (Send-WebhookAlert -Url ([string]$monitorConfig.WebhookUrl) -Result $resultForAlert -Reason 'cloud-backup' -SendItEmail ([bool]$monitorConfig.NotifyItEmailEnabled)) {
            $state.LastDeliveredFailure = $failure
        }
    }
    catch { }
    Save-CloudState -State $state -Path $cloudStatePath
}

if ($LoadFunctionsOnly) { return }

if ($Setup -and $SetupSharePoint) { throw 'Choose either -Setup or -SetupSharePoint.' }
if ($ResolveWith -and (-not $Once -or -not $Repair -or $RelativePath.Count -ne 1)) {
    throw 'Manual resolution requires -Once -Repair and exactly one -RelativePath.'
}
if ($SetupSharePoint) {
    if (-not $SharePointLibraryUrl -or -not $SourceRoot) {
        throw 'Provide both -SharePointLibraryUrl and -SourceRoot.'
    }
    $root = Normalize-CloudLocalRoot $SourceRoot
    $rootIo = if ($root.Length -ge 248) { ConvertTo-CloudExtendedPath $root } else { $root }
    if (-not (Test-Path -LiteralPath $rootIo -PathType Container)) { throw "Source folder is unavailable: $root" }
    if (Test-Path -LiteralPath $StatePath) {
        throw "Existing backup state belongs to another target or run: $StatePath. Keep it; use a fresh state path or ask IT to migrate it."
    }
    $run = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'OneDriveCloudBackup' -ErrorAction SilentlyContinue
    if ($run -and $run.OneDriveCloudBackup) { throw 'Disable the running cloud backup before changing its target.' }
    $location = Get-SharePointLibraryLocation -Url $SharePointLibraryUrl
    $account = if (-not ($TenantId -or $ClientId -or $CertificateThumbprint)) {
        Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\OneDrive\Accounts\Business1' -ErrorAction Stop
    } else { $null }
    $draft = New-SharePointBackupDraft -Root $root -Location $location -TenantId $TenantId `
        -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -OneDriveAccount $account
    Connect-CloudGraph -Config $draft -Interactive:($draft.AuthMode -eq 'Delegated')
    $resolved = Resolve-SharePointLibraryDrive -Location $location
    $draft.SiteId = $resolved.SiteId
    $draft.DriveId = $resolved.DriveId
    $draft.LibraryWebUrl = $resolved.LibraryWebUrl
    New-Item -ItemType Directory -Path (Split-Path -Parent $ConfigPath) -Force | Out-Null
    if (Test-Path -LiteralPath $ConfigPath) {
        $backupPath = '{0}.before-sharepoint-{1}.bak' -f $ConfigPath, (Get-Date -Format 'yyyyMMdd-HHmmss')
        Copy-Item -LiteralPath $ConfigPath -Destination $backupPath -ErrorAction Stop
        Write-Host "Previous backup config preserved at $backupPath"
    }
    $draft | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $ConfigPath -Encoding UTF8
    Write-Host "SharePoint source: $root"
    Write-Host "Verified library: $($draft.LibraryWebUrl)"
    Write-Host "Signed-in account: $($draft.Account)"
    Write-Host 'Automatic backup remains OFF. First verify one matching file with -Once -Repair -RelativePath before -Enable.'
    return
}

if ($Setup) {
    $account = Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\OneDrive\Accounts\Business1' -ErrorAction Stop
    $draft = [pscustomobject]@{
        SourceRoot = [string]$account.UserFolder
        TenantId = [string]$account.ConfiguredTenantId
        Account = [string]$account.UserEmail
        DriveId = ''
    }
    Connect-CloudGraph -Config $draft -Interactive
    $drive = Invoke-CloudGraph -Method GET -Uri 'https://graph.microsoft.com/v1.0/me/drive'
    if (-not $drive.id) { throw 'Could not identify the signed-in OneDrive drive.' }
    $draft.DriveId = [string]$drive.id
    New-Item -ItemType Directory -Path (Split-Path -Parent $ConfigPath) -Force | Out-Null
    $draft | ConvertTo-Json | Set-Content -LiteralPath $ConfigPath -Encoding UTF8
    Write-Host "Cloud backup configured for $($draft.Account): $($draft.SourceRoot)"
    Write-Host 'Use -Once -Repair -RelativePath "folder\file.ext" to test a verified file. Use -Once -Repair -BaselineAll for a guarded inventory.'
    return
}

if ($Disable) {
    $runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    Remove-ItemProperty -Path $runKey -Name 'OneDriveCloudBackup' -ErrorAction SilentlyContinue
    Set-Content -LiteralPath $StopPath -Value 'disabled' -Encoding ASCII
    Write-Host 'Cloud backup disabled. The watcher will stop within 30 seconds.'
    return
}

$config = Get-CloudConfig

if ($Enable) {
    Connect-CloudGraph -Config $config
    $check = Invoke-CloudGraph -Method GET -Uri ('https://graph.microsoft.com/v1.0/drives/{0}' -f [Uri]::EscapeDataString([string]$config.DriveId))
    if (-not $check.id) { throw 'Configured cloud drive is unavailable.' }
    if ($config.TargetType -eq 'SharePoint') {
        $driveUri = [Uri]$check.webUrl
        $expectedUri = [Uri]$config.LibraryWebUrl
        if ($driveUri.Host -ine $expectedUri.Host -or
            [Uri]::UnescapeDataString($driveUri.AbsolutePath).TrimEnd('/') -ine [Uri]::UnescapeDataString($expectedUri.AbsolutePath).TrimEnd('/')) {
            throw 'Configured SharePoint drive no longer matches the verified library URL.'
        }
    }
    $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $command = '"{0}" -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "{1}"' -f $powershell, $PSCommandPath
    $runKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
    if (-not (Test-Path -LiteralPath $runKey)) { New-Item -Path $runKey -Force | Out-Null }
    Set-ItemProperty -Path $runKey -Name 'OneDriveCloudBackup' -Value $command -ErrorAction Stop
    if (Test-Path -LiteralPath $StopPath) { Remove-Item -LiteralPath $StopPath -Force }
    Start-Process -FilePath $powershell -ArgumentList @('-NoProfile', '-WindowStyle', 'Hidden', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $PSCommandPath)) -WindowStyle Hidden | Out-Null
    Write-Host 'Cloud backup enabled for this Windows user.'
    return
}

if ($Once) {
    if ($RelativePath.Count -eq 0 -and -not $BaselineAll) { throw 'Specify -RelativePath for a targeted sync, or -BaselineAll for a full inventory.' }
    Connect-CloudGraph -Config $config
    $targetPaths = if ($RelativePath.Count -gt 0) { $RelativePath } else { $null }
    if ($Repair) {
        $repairPaths = if ($targetPaths) { @($targetPaths) } else {
            @(Get-LocalFiles -Root $config.SourceRoot | ForEach-Object { Get-CloudLocalRelativePath -Config $config -FullPath $_.FullName })
        }
        $errors = New-Object 'System.Collections.Generic.List[string]'
        $pushed = 0; $pulled = 0; $adopted = 0
        foreach ($path in $repairPaths) {
            $repairArgs = @{ Config = $config; RelativePath = $path }
            if ($ResolveWith) { $repairArgs.ResolveWith = $ResolveWith }
            $repair = Invoke-CloudPathRepair @repairArgs
            $pushed += $repair.Pushed; $pulled += $repair.Pulled; $adopted += $repair.Adopted
            foreach ($errorText in @($repair.Errors)) { $errors.Add([string]$errorText) }
        }
        $result = [pscustomobject]@{ Pushed = $pushed; Pulled = $pulled; Adopted = $adopted; Failed = $errors.Count; Errors = @($errors) }
    }
    else { $result = Invoke-CloudScan -Config $config -Backfill:$Backfill -RelativePaths $targetPaths }
    if (-not $NoAlerts) { Send-CloudStatus -Config $config -Result $result }
    $result | ConvertTo-Json -Depth 4
    if ($result.Failed -gt 0) { exit 1 }
    return
}

$watcher = New-Object IO.FileSystemWatcher($config.SourceRoot)
$watcher.IncludeSubdirectories = $true
$watcher.EnableRaisingEvents = $true
$watcher.NotifyFilter = [IO.NotifyFilters]'FileName, LastWrite, Size, DirectoryName'
$sourceId = 'OneDriveCloudBackup-' + [guid]::NewGuid().ToString('N')
$eventNames = @('Changed', 'Created', 'Deleted', 'Renamed', 'Error')
foreach ($eventName in $eventNames) {
    Register-ObjectEvent -InputObject $watcher -EventName $eventName -SourceIdentifier "$sourceId-$eventName" | Out-Null
}
$mutexName = 'Local\OneDriveCloudBackup-' + ($config.Account -replace '[^a-zA-Z0-9]', '-')
$mutex = New-Object Threading.Mutex($false, $mutexName)
if (-not $mutex.WaitOne(0)) {
    foreach ($eventName in $eventNames) { Unregister-Event -SourceIdentifier "$sourceId-$eventName" -ErrorAction SilentlyContinue }
    $watcher.Dispose()
    $mutex.Dispose()
    return
}
$versionPath = Join-Path $PSScriptRoot 'version.json'
$runningVersion = if (Test-Path -LiteralPath $versionPath) { (Get-Content -LiteralPath $versionPath -Raw | ConvertFrom-Json).version } else { '' }
$startupState = Read-CloudState
$startupState.LastCycleUtc = [DateTime]::UtcNow.ToString('o')
Save-CloudState -State $startupState
$restart = $false
$lastAuthCheckUtc = [DateTime]::MinValue
$lastReconcileUtc = [DateTime]::MinValue
$lastRemoteDeltaUtc = [DateTime]::MinValue
$bidirectionalRepair = Test-CloudBidirectionalRepairEnabled -Config $config
try {
    while ($true) {
        if (Test-Path -LiteralPath $StopPath) { break }
        Wait-Event -Timeout 30 | Out-Null
        $pending = [ordered]@{}
        $state = Read-CloudState
        foreach ($path in @($state.PendingPaths)) { $pending[[string]$path] = $true }
        $events = @(Get-Event | Where-Object { $_.SourceIdentifier.StartsWith($sourceId + '-') })
        foreach ($event in $events) {
            if ($event.SourceIdentifier -eq "$sourceId-Error") {
                $state.WatcherOverflow = $true
                Write-CloudLog 'WARN watcher lost events; scheduling local reconciliation.'
            }
            else {
                $path = [string]$event.SourceEventArgs.FullPath
                if ($path.StartsWith($config.SourceRoot + '\', [StringComparison]::OrdinalIgnoreCase)) {
                    $relative = $path.Substring($config.SourceRoot.Length).TrimStart('\')
                    if ($relative) { $pending[$relative] = $true }
                }
            }
            Remove-Event -EventIdentifier $event.EventIdentifier -ErrorAction SilentlyContinue
        }
        $state.PendingPaths = @($pending.Keys)
        $state.LastCycleUtc = [DateTime]::UtcNow.ToString('o')
        Save-CloudState -State $state
        if ($events.Count -gt 0) { Start-Sleep -Seconds 3 }

        $errors = New-Object 'System.Collections.Generic.List[string]'
        try {
            $nowUtc = [DateTime]::UtcNow
            if ($state.WatcherOverflow -or ($nowUtc - $lastReconcileUtc).TotalMinutes -ge 5) {
                foreach ($relative in (Get-CloudReconciliationPaths -Config $config -State $state -KnownOnly:$bidirectionalRepair)) { $pending[$relative] = $true }
                $state.PendingPaths = @($pending.Keys)
                $state.WatcherOverflow = $false
                Save-CloudState -State $state
                $lastReconcileUtc = $nowUtc
            }
            if ($lastAuthCheckUtc -eq [DateTime]::MinValue -or $pending.Count -gt 0 -or (Test-CloudAuthCheckDue -Config $config -LastCheckUtc $lastAuthCheckUtc -NowUtc $nowUtc)) {
                Connect-CloudGraph -Config $config
                $lastAuthCheckUtc = $nowUtc
            }
            if ($bidirectionalRepair -and ($nowUtc - $lastRemoteDeltaUtc).TotalMinutes -ge 5) {
                foreach ($relative in (Get-CloudRemoteChangedPaths -Config $config)) { $pending[$relative] = $true }
                $state = Read-CloudState
                $state.PendingPaths = @($pending.Keys)
                Save-CloudState -State $state
                $lastRemoteDeltaUtc = $nowUtc
            }
            foreach ($relative in @($pending.Keys)) {
                # Give the native client a chance and avoid uploading a file still being saved.
                $pendingFile = Join-Path $config.SourceRoot $relative
                if (Test-Path -LiteralPath $pendingFile -PathType Leaf) {
                    if (([DateTime]::UtcNow - (Get-Item -LiteralPath $pendingFile).LastWriteTimeUtc).TotalSeconds -lt 60) { continue }
                }
                $result = if ($bidirectionalRepair) {
                    Invoke-CloudPathRepair -Config $config -RelativePath $relative
                }
                else { Invoke-CloudScan -Config $config -RelativePaths @($relative) }
                if ($result.Failed -gt 0) {
                    foreach ($message in $result.Errors) { $errors.Add([string]$message) }
                }
                else {
                    $pending.Remove($relative)
                    $state = Read-CloudState
                    $state.PendingPaths = @($pending.Keys)
                    Save-CloudState -State $state
                }
            }
        }
        catch {
            $lastAuthCheckUtc = [DateTime]::MinValue
            $errors.Add($_.Exception.Message)
            Write-CloudLog "ERROR cloud queue: $($_.Exception.Message)"
        }
        $state = Read-CloudState
        if ($state.WatcherOverflow) { $errors.Add('File watcher lost changes; IT must run a full inventory.') }
        if (-not $NoAlerts) { Send-CloudStatus -Config $config -Result ([pscustomobject]@{ Failed = $errors.Count; Errors = @($errors) }) }
        else {
            $state.LastFailure = @($errors) -join '; '
            Save-CloudState -State $state
        }
        if ($errors.Count -eq 0) {
            $state = Read-CloudState
            $state.LastSuccessfulCycleUtc = [DateTime]::UtcNow.ToString('o')
            Save-CloudState -State $state
        }
        $diskVersion = if (Test-Path -LiteralPath $versionPath) { (Get-Content -LiteralPath $versionPath -Raw | ConvertFrom-Json).version } else { '' }
        if ($diskVersion -ne $runningVersion) {
            $restart = $true
            break
        }
    }
}
finally {
    foreach ($eventName in $eventNames) { Unregister-Event -SourceIdentifier "$sourceId-$eventName" -ErrorAction SilentlyContinue }
    $watcher.Dispose()
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
if ($restart) {
    $powershell = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    Start-Process -FilePath $powershell -ArgumentList @('-NoProfile', '-WindowStyle', 'Hidden', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $PSCommandPath)) -WindowStyle Hidden | Out-Null
}
