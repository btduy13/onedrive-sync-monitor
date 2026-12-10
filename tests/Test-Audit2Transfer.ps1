param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
# Uploads and Graph calls of the engine against a Graph-like stub on 127.0.0.1 (audit round 2,
# transfer half). The real engine functions run through the pinned Graph SDK 2.41.0 when it is
# installed: Invoke-MgGraphRequest is wrapped only to point graph.microsoft.com at the stub, and
# any other host is refused. The SDK is connected with a fake access token, which the SDK keeps
# in this process only (ContextScope Process, checked before any request); Disconnect-MgGraph is
# never called and ~\.mg is compared before and after. Every write goes to a temporary folder;
# LOCALAPPDATA is redirected before the engine is loaded.
$scratch = Join-Path $env:TEMP ('OdsmAudit2Transfer-' + [guid]::NewGuid().ToString('N'))
$savedLocalAppData = $env:LOCALAPPDATA
$env:LOCALAPPDATA = Join-Path $scratch 'appdata'
New-Item -ItemType Directory -Path $env:LOCALAPPDATA -Force | Out-Null
$engineRoot = $SourceRoot
. (Join-Path $engineRoot 'MultiLibrarySync.ps1') -LoadFunctionsOnly

$script:XferFailed = 0
$script:XferPassed = 0
function Assert($Condition, [string]$Message) { if (-not $Condition) { throw $Message } }
function Invoke-XferCase([string]$Name, [scriptblock]$Body) {
    $clock = [Diagnostics.Stopwatch]::StartNew()
    try {
        & $Body
        $script:XferPassed++
        Write-Host ('PASS: {0} ({1:N1}s)' -f $Name, $clock.Elapsed.TotalSeconds)
    }
    catch {
        $script:XferFailed++
        Write-Host ('FAIL: {0}: {1}' -f $Name, ($_.Exception.Message -replace '\s+', ' '))
    }
    finally { $script:CloudThrottleStore = $null }
}
function Get-XferSha([byte[]]$Bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '') } finally { $sha.Dispose() }
}
function New-XferFile([string]$Path, [long]$Length, [int]$Seed) {
    # Writes through the literal .NET API (no wildcard, long paths as \\?\) and returns the SHA-256.
    $bytes = New-Object byte[] $Length
    (New-Object Random $Seed).NextBytes($bytes)
    [IO.File]::WriteAllBytes($Path, $bytes)
    return (Get-XferSha $bytes)
}
function Get-XferMgSnapshot {
    $mg = Join-Path $env:USERPROFILE '.mg'
    if (-not (Test-Path -LiteralPath $mg)) { return '(none)' }
    return (@(Get-ChildItem -LiteralPath $mg -Recurse -Force | Sort-Object FullName | ForEach-Object { '{0}|{1}|{2}' -f $_.FullName, $_.Length, $_.LastWriteTimeUtc.Ticks }) -join ';')
}

# ---------------------------------------------------------------------------------------------
# Graph-like stub. Runs in its own runspace; the test reads its records through $XferStub.
#   /graph/v1.0/drives/<d>/root                         GET  -> root folder
#   /graph/v1.0/drives/<d>/items/<id>                   GET  -> item (eTag, downloadUrl)
#   /graph/v1.0/drives/<d>/items/<id>/content           PUT  -> simple update (If-Match checked)
#   /graph/v1.0/drives/<d>/items/<p>:/<name>:/content   PUT  -> simple create
#   .../createUploadSession                             POST -> session /up/<sid> (plan from SessionPlan)
#   /up/<sid>  PUT chunk (416 on a range it does not expect), GET status, DELETE cancel
#   /dl/<id>   GET download (optionally cut after 64 KB once)
#   /graph/v1.0/test/throttle                           GET  -> always 429, Retry-After: 2
$stubCode = @'
param($Listener, $Stub)
function Send-Reply($Context, [int]$Status, $Object, [hashtable]$Headers = @{}) {
    $response = $Context.Response
    $response.StatusCode = $Status
    foreach ($key in $Headers.Keys) { $response.Headers[$key] = [string]$Headers[$key] }
    if ($null -ne $Object) {
        $bytes = [Text.Encoding]::UTF8.GetBytes(($Object | ConvertTo-Json -Compress -Depth 6))
        $response.ContentType = 'application/json'
        $response.ContentLength64 = $bytes.Length
        $response.OutputStream.Write($bytes, 0, $bytes.Length)
    }
    else { $response.ContentLength64 = 0 }
    $response.Close()
    return $Status
}
function Get-Sha([byte[]]$Bytes) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-', '') } finally { $sha.Dispose() }
}
function Get-ItemObject([string]$Id) {
    $item = $Stub.Items[$Id]
    $object = [ordered]@{ id = $Id; name = [string]$item.Name; eTag = [string]$item.ETag; size = [long]$item.Size; file = @{} }
    if ($Stub.Downloads.ContainsKey($Id)) { $object['@microsoft.graph.downloadUrl'] = 'http://127.0.0.1:' + $Stub.Port + '/dl/' + $Id }
    return $object
}
function Save-Upload([string]$Kind, [string]$Id, [byte[]]$Bytes, [long]$Length) {
    $item = $Stub.Items[$Id]
    $Stub.Seq++
    $item.ETag = '"{' + $Id + '},' + $Stub.Seq + '"'
    $item.Size = $Length
    [void]$Stub.Uploads.Add([pscustomobject]@{ Kind = $Kind; Id = $Id; Name = [string]$item.Name; Length = $Length; Sha = (Get-Sha $Bytes) })
}
while ($Listener.IsListening) {
    try { $context = $Listener.GetContext() } catch { break }
    $request = $context.Request
    $raw = $request.RawUrl; $query = ''
    if ($raw.Contains('?')) { $query = $raw.Substring($raw.IndexOf('?') + 1); $raw = $raw.Substring(0, $raw.IndexOf('?')) }
    $method = $request.HttpMethod
    $range = [string]$request.Headers['Content-Range']
    $ifMatch = [string]$request.Headers['If-Match']
    $body = New-Object byte[] 0
    $outcome = ''
    try {
        if ($request.HasEntityBody) { $memory = New-Object IO.MemoryStream; $request.InputStream.CopyTo($memory); $body = $memory.ToArray() }
        if ($raw -match '^/graph/v1\.0/drives/[^/]+/root$' -and $method -eq 'GET') {
            $outcome = Send-Reply $context 200 ([ordered]@{ id = 'ROOT'; name = 'root'; folder = @{} })
        }
        elseif ($raw -match '^/graph/v1\.0/drives/[^/]+/items/([^/:]+)$' -and $method -eq 'GET') {
            if ($Stub.Items.ContainsKey($Matches[1])) { $outcome = Send-Reply $context 200 (Get-ItemObject $Matches[1]) }
            else { $outcome = Send-Reply $context 404 @{ error = @{ code = 'itemNotFound'; message = 'The resource could not be found.' } } }
        }
        elseif ($raw -match '^/graph/v1\.0/drives/[^/]+/items/([^/:]+)/content$' -and $method -eq 'PUT') {
            $id = $Matches[1]
            if (-not $Stub.Items.ContainsKey($id)) { $outcome = Send-Reply $context 404 @{ error = @{ code = 'itemNotFound' } } }
            elseif ($ifMatch -and $ifMatch -ne [string]$Stub.Items[$id].ETag) { $outcome = Send-Reply $context 412 @{ error = @{ code = 'resourceModified' } } }
            else { Save-Upload 'put' $id $body $body.Length; $outcome = Send-Reply $context 200 (Get-ItemObject $id) }
        }
        elseif ($raw -match '^/graph/v1\.0/drives/[^/]+/items/([^/:]+):/([^/]+):/content$' -and $method -eq 'PUT') {
            $Stub.Seq++
            $id = 'NEW' + $Stub.Seq
            $Stub.Items[$id] = [hashtable]::Synchronized(@{ Name = [Uri]::UnescapeDataString($Matches[2]); ETag = ''; Size = 0 })
            Save-Upload 'put' $id $body $body.Length
            $outcome = Send-Reply $context 201 (Get-ItemObject $id)
        }
        elseif ($raw -match '^/graph/v1\.0/drives/[^/]+/items/([^/:]+)(:/([^/]+):)?/createUploadSession$' -and $method -eq 'POST') {
            $itemId = $null; $name = ''
            if ($Matches[2]) { $name = [Uri]::UnescapeDataString($Matches[3]) } else { $itemId = $Matches[1] }
            if ($itemId -and -not $Stub.Items.ContainsKey($itemId)) { $outcome = Send-Reply $context 404 @{ error = @{ code = 'itemNotFound' } } }
            elseif ($itemId -and $ifMatch -and $ifMatch -ne [string]$Stub.Items[$itemId].ETag) { $outcome = Send-Reply $context 412 @{ error = @{ code = 'resourceModified' } } }
            else {
                $plan = @{}
                if ($Stub.SessionPlan.Count -gt 0) { $plan = $Stub.SessionPlan[0]; $Stub.SessionPlan.RemoveAt(0) }
                $Stub.Seq++
                $sid = 'S' + $Stub.Seq
                $session = [hashtable]::Synchronized(@{ Id = $sid; ItemId = $itemId; Name = $name; Next = [long]0; Total = [long]-1; Data = (New-Object IO.MemoryStream)
                    Plan = $plan; Chunks = 0; Gone = $false; Committed = $false; Cancelled = $false; IfMatch = $ifMatch; Overlaps = 0; Refused = 0; StatusReads = 0; Done = @{} })
                if ($plan.ContainsKey('PreData')) { $pre = [byte[]]$plan.PreData; $session.Data.Write($pre, 0, $pre.Length); $session.Next = [long]$pre.Length }
                if ($itemId -and $plan.ContainsKey('ETagAfterCreate')) { $Stub.Items[$itemId].ETag = [string]$plan.ETagAfterCreate }
                $Stub.Sessions[$sid] = $session
                [void]$Stub.SessionOrder.Add($sid)
                $outcome = Send-Reply $context 200 ([ordered]@{ uploadUrl = ('http://127.0.0.1:' + $Stub.Port + '/up/' + $sid); expirationDateTime = '2030-01-01T00:00:00Z'; nextExpectedRanges = @('0-') })
            }
        }
        elseif ($raw -match '^/up/([^/]+)$') {
            $session = $Stub.Sessions[$Matches[1]]
            if ($null -ne $session -and $method -eq 'PUT' -and -not $session.Gone -and $session.Plan.ContainsKey('GoneAfterChunks') -and $session.Chunks -ge [int]$session.Plan.GoneAfterChunks) { $session.Gone = $true }
            if ($null -eq $session -or $session.Gone) { $outcome = Send-Reply $context 404 @{ error = @{ code = 'itemNotFound'; message = 'The upload session was not found.' } } }
            elseif ($method -eq 'GET') {
                $session.StatusReads++
                $outcome = Send-Reply $context 200 ([ordered]@{ expirationDateTime = '2030-01-01T00:00:00Z'; nextExpectedRanges = @([string]$session.Next + '-') })
            }
            elseif ($method -eq 'DELETE') { $session.Cancelled = $true; $session.Gone = $true; $outcome = Send-Reply $context 204 $null }
            elseif ($method -eq 'PUT' -and $range -match '^bytes (\d+)-(\d+)/(\d+)$') {
                $start = [long]$Matches[1]; $end = [long]$Matches[2]; $total = [long]$Matches[3]
                if ($start -ne $session.Next) {
                    if ($start -lt $session.Next) { $session.Overlaps++ }
                    $session.Refused++
                    $outcome = Send-Reply $context 416 @{ error = @{ code = 'invalidRange'; message = 'The uploaded fragment overlaps with data that has already been received.'; nextExpectedRanges = @([string]$session.Next + '-') } }
                }
                elseif ($body.Length -ne ($end - $start + 1)) { $outcome = Send-Reply $context 400 @{ error = @{ code = 'invalidRequest'; message = 'length' } } }
                elseif ($session.Plan.ContainsKey('AbortBeforeStoreAt') -and [long]$session.Plan.AbortBeforeStoreAt -eq $start -and -not $session.Done['before']) {
                    $session.Done['before'] = $true; $context.Response.Abort(); $outcome = 'ABORTED before storing'
                }
                else {
                    $session.Data.Position = $start
                    $session.Data.Write($body, 0, $body.Length)
                    $session.Next = $end + 1; $session.Total = $total; $session.Chunks++
                    if ($session.Plan.ContainsKey('AbortAfterStoreAt') -and [long]$session.Plan.AbortAfterStoreAt -eq $start -and -not $session.Done['after']) {
                        $session.Done['after'] = $true; $context.Response.Abort(); $outcome = 'ABORTED after storing'
                    }
                    elseif ($session.Next -ge $total) {
                        $id = $session.ItemId
                        if (-not $id) { $Stub.Seq++; $id = 'NEW' + $Stub.Seq; $Stub.Items[$id] = [hashtable]::Synchronized(@{ Name = $session.Name; ETag = ''; Size = 0 }) }
                        Save-Upload 'session' $id $session.Data.ToArray() $total
                        $session.Committed = $true; $session.Gone = $true
                        $outcome = Send-Reply $context 201 (Get-ItemObject $id)
                    }
                    else { $outcome = Send-Reply $context 202 ([ordered]@{ expirationDateTime = '2030-01-01T00:00:00Z'; nextExpectedRanges = @([string]$session.Next + '-') }) }
                }
            }
            else { $outcome = Send-Reply $context 400 @{ error = @{ code = 'invalidRequest' } } }
        }
        elseif ($raw -match '^/dl/([^/]+)$' -and $method -eq 'GET') {
            $content = [byte[]]$Stub.Downloads[$Matches[1]]
            $response = $context.Response
            $response.StatusCode = 200; $response.ContentType = 'application/octet-stream'; $response.ContentLength64 = $content.Length
            if ([int]$Stub.DownloadCuts[$Matches[1]] -gt 0) {
                $Stub.DownloadCuts[$Matches[1]] = [int]$Stub.DownloadCuts[$Matches[1]] - 1
                $response.OutputStream.Write($content, 0, [Math]::Min(65536, $content.Length)); $response.OutputStream.Flush()
                Start-Sleep -Milliseconds 100
                $response.Abort(); $outcome = 'ABORTED download after 64 KB'
            }
            else { $response.OutputStream.Write($content, 0, $content.Length); $response.Close(); $outcome = 200 }
        }
        elseif ($raw -eq '/graph/v1.0/test/throttle' -and $method -eq 'GET') {
            $outcome = Send-Reply $context 429 @{ error = @{ code = 'activityLimitReached'; message = 'throttled' } } @{ 'Retry-After' = '2' }
        }
        else { [void]$Stub.Errors.Add("unexpected $method $raw"); $outcome = Send-Reply $context 400 @{ error = @{ code = 'invalidRequest'; message = 'unknown route' } } }
    }
    catch { [void]$Stub.Errors.Add("stub error on $method $raw : $($_.Exception.Message)"); try { $context.Response.Abort() } catch { } }
    [void]$Stub.Log.Add([pscustomobject]@{ Method = $method; Path = $raw; Query = $query; Range = $range; IfMatch = $ifMatch; Length = $body.Length; Outcome = [string]$outcome })
}
'@

function Start-XferStub {
    $listener = $null
    for ($try = 0; $try -lt 20 -and $null -eq $listener; $try++) {
        $port = Get-Random -Minimum 20000 -Maximum 60000
        $candidate = New-Object Net.HttpListener
        $candidate.Prefixes.Add("http://127.0.0.1:$port/")
        try { $candidate.Start(); $listener = $candidate } catch { $candidate.Close() }
    }
    if ($null -eq $listener) { throw 'Could not start the 127.0.0.1 stub.' }
    $stub = [hashtable]::Synchronized(@{ Port = $port; Seq = 0
        Log = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        Errors = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        Uploads = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        SessionPlan = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        SessionOrder = [Collections.ArrayList]::Synchronized((New-Object Collections.ArrayList))
        Items = [hashtable]::Synchronized(@{}); Sessions = [hashtable]::Synchronized(@{})
        Downloads = [hashtable]::Synchronized(@{}); DownloadCuts = [hashtable]::Synchronized(@{}) })
    $shell = [powershell]::Create()
    [void]$shell.AddScript($stubCode).AddArgument($listener).AddArgument($stub)
    $handle = $shell.BeginInvoke()
    return [pscustomobject]@{ Listener = $listener; Stub = $stub; Shell = $shell; Handle = $handle }
}
function Stop-XferStub($Server) {
    if ($null -eq $Server) { return }
    try { $Server.Listener.Stop(); $Server.Listener.Close() } catch { }
    try { [void]$Server.Shell.EndInvoke($Server.Handle) } catch { }
    $Server.Shell.Dispose()
}
function Reset-XferStub {
    $XferStub.Log.Clear(); $XferStub.Errors.Clear(); $XferStub.Uploads.Clear(); $XferStub.SessionPlan.Clear(); $XferStub.SessionOrder.Clear()
}
function Add-XferItem([string]$Id, [string]$Name) {
    $XferStub.Items[$Id] = [hashtable]::Synchronized(@{ Name = $Name; ETag = ('"{' + $Id + '},1"'); Size = 0 })
    return [pscustomobject]@{ id = $Id; name = $Name; eTag = ('"{' + $Id + '},1"') }
}
function Get-XferUpload([string]$Id) { return ,@($XferStub.Uploads | Where-Object { $_.Id -eq $Id }) }
function Get-XferSessions { return ,@($XferStub.SessionOrder | ForEach-Object { $XferStub.Sessions[$_] }) }
function Get-XferLog([string]$Method, [string]$Like) { return ,@($XferStub.Log | Where-Object { $_.Method -eq $Method -and $_.Path -like $Like }) }

# The real SDK cmdlet does the request; only the host is changed, and only graph.microsoft.com.
function Invoke-MgGraphRequest {
    [CmdletBinding()]
    param([string]$Method, [string]$Uri, $Body, [string]$ContentType, $Headers, [string]$InputFilePath, [string]$OutputFilePath, [string]$OutputType)
    $prefix = 'http://127.0.0.1:' + $XferStub.Port + '/'
    $target = $Uri
    if ($Uri.StartsWith('https://graph.microsoft.com/', [StringComparison]::OrdinalIgnoreCase)) { $target = $prefix + 'graph/' + $Uri.Substring(28) }
    if (-not $target.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { throw "The test refused a request to $Uri" }
    $PSBoundParameters['Uri'] = $target
    Microsoft.Graph.Authentication\Invoke-MgGraphRequest @PSBoundParameters
}

$mgBefore = Get-XferMgSnapshot
$server = $null
try {
    # -----------------------------------------------------------------------------------------
    # Unit cases (no SDK needed).
    Invoke-XferCase 'G4 a reset, closed or failed connection is retryable for chunks and downloads' {
        $wrap = { param($Inner) [Management.Automation.MethodInvocationException]::new('Exception calling "GetResponse"', $Inner) }
        foreach ($status in 'ConnectionClosed', 'ReceiveFailure', 'SendFailure', 'KeepAliveFailure') {
            $web = [Net.WebException]::new("web $status", [Net.WebExceptionStatus]$status)
            Assert (Test-CloudChunkRetryable (& $wrap $web)) "WebException $status is not retryable."
        }
        $socket = [Net.Sockets.SocketException]::new(10054)
        Assert (Test-CloudChunkRetryable (& $wrap ([IO.IOException]::new('Unable to read data from the transport connection', $socket)))) 'IOException(SocketException) is not retryable.'
        Assert (Test-CloudChunkRetryable (& $wrap ([Net.WebException]::new('closed', ([IO.IOException]::new('io', $socket)), [Net.WebExceptionStatus]::UnknownError, $null)))) 'A SocketException deep in the chain is not retryable.'
        Assert (Test-CloudChunkRetryable $socket) 'A bare SocketException is not retryable.'
        Assert (-not (Test-CloudChunkRetryable (& $wrap ([Net.WebException]::new('dns', [Net.WebExceptionStatus]::NameResolutionFailure))))) 'A name resolution failure became retryable.'
        Assert (-not (Test-CloudChunkRetryable (& $wrap ([Net.WebException]::new('tls', [Net.WebExceptionStatus]::TrustFailure))))) 'A TLS trust failure became retryable.'
        Assert (-not (Test-CloudChunkRetryable ([InvalidOperationException]::new('other')))) 'An unrelated failure became retryable.'
        $conflict = [InvalidOperationException]::new('HTTP 409', [IO.IOException]::new('io'))
        $conflict | Add-Member NoteProperty ResponseStatusCode 409
        Assert (-not (Test-CloudChunkRetryable $conflict)) 'A 409 with an IOException inside became retryable.'
    }

    # -----------------------------------------------------------------------------------------
    # SEC-1 and the request-context contract, in child processes with a stub Graph module laid out
    # like the bundled package (the real Setup function extracts it; nothing can reach a network).
    $childScript = Join-Path $scratch 'runtime-child.ps1'
    [IO.File]::WriteAllText($childScript, @'
param([string]$Repo, [string]$Work, [switch]$NoRequestContext)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$log = Join-Path $Work 'stub-graph.log'
$env:ODSM_XFER_STUB_LOG = $log
$payload = Join-Path $Work 'payload'
New-Item -ItemType Directory -Force -Path $payload | Out-Null
$module = @(
    'function Get-MgContext { [pscustomobject]@{ TenantId = ''t1''; Account = ''user@example.invalid''; Scopes = @(''Files.ReadWrite'') } }',
    'function Connect-MgGraph { throw ''STUB: Connect-MgGraph was called'' }',
    'function Invoke-MgGraphRequest { [CmdletBinding()] param($Method, $Uri, $OutputType, $Body, $ContentType, $Headers) [IO.File]::AppendAllText($env:ODSM_XFER_STUB_LOG, "REQUEST $Method $Uri`r`n"); [pscustomobject]@{ id = ''drive'' } }')
if (-not $NoRequestContext) { $module += 'function Set-MgRequestContext { [CmdletBinding()] param($MaxRetry, $RetryDelay, $RetriesTimeLimit, $ClientTimeout) [IO.File]::AppendAllText($env:ODSM_XFER_STUB_LOG, "SET MaxRetry=$MaxRetry`r`n") }' }
$module += 'Export-ModuleMember -Function *'
$zipPath = Join-Path $payload 'Graph.Authentication.zip'
$zip = [IO.Compression.ZipFile]::Open($zipPath, 'Create')
foreach ($entry in @(
    @('Microsoft.Graph.Authentication/2.41.0/Microsoft.Graph.Authentication.psd1', "@{ ModuleVersion = '2.41.0'; RootModule = 'stub.psm1'; FunctionsToExport = '*' }"),
    @('Microsoft.Graph.Authentication/2.41.0/stub.psm1', ($module -join "`r`n")))) {
    $writer = New-Object IO.StreamWriter(($zip.CreateEntry($entry[0])).Open()); $writer.Write($entry[1]); $writer.Dispose()
}
$zip.Dispose()
$sha = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
[IO.File]::WriteAllText((Join-Path $payload 'GraphDependency.json'), (@{ Version = '2.41.0'; Sha256 = $sha } | ConvertTo-Json))
. (Join-Path $Repo 'Setup-CompanyOneDrive.ps1') -LoadFunctionsOnly
$script:companyPayloadRoot = $payload
$install = Join-Path $Work 'install'
New-Item -ItemType Directory -Force -Path $install | Out-Null
Copy-Item -LiteralPath (Join-Path $Repo 'OneDriveCloudBackup.ps1') -Destination $install
$config = [pscustomobject]@{ AuthMode = 'Delegated'; TenantId = 't1'; Account = 'user@example.invalid' }
function Read-Pointer { return ([IO.File]::ReadAllText((Join-Path $install 'graph-runtime.json')) | ConvertFrom-Json).ManifestPath }
# 1. Fresh install, then 2. a reinstall over a runtime folder with a changed file: Setup writes
# GraphRuntime-<sha16>-<guid> because the loaded DLLs of the old folder must not be overwritten.
Initialize-CompanyDependency -InstallPath $install
'RUNTIME1 ' + (Read-Pointer).Substring($install.Length + 1)
. (Join-Path $install 'OneDriveCloudBackup.ps1') -LoadFunctionsOnly
try { Connect-CloudGraph -Config $config -UseCachedAuthentication; 'CONNECT1 ok' } catch { 'CONNECT1 ' + $_.Exception.Message }
Set-Content -LiteralPath (Read-Pointer) -Value '# changed' -Encoding ASCII
Initialize-CompanyDependency -InstallPath $install
'RUNTIME2 ' + (Read-Pointer).Substring($install.Length + 1)
try { Connect-CloudGraph -Config $config -UseCachedAuthentication; 'CONNECT2 ok' } catch { 'CONNECT2 ' + $_.Exception.Message }
[IO.File]::ReadAllLines($log) | ForEach-Object { 'LOG ' + $_ }
# Folder names Setup never writes stay refused.
$h16 = $sha.Substring(0, 16)
foreach ($name in @(
    ('GraphRuntime-' + $h16 + '-' + ('a' * 31)), ('GraphRuntime-' + $h16 + '-' + ('a' * 33)), ('GraphRuntime-' + $h16 + '-' + ('g' * 32)),
    ('GraphRuntime-' + $h16 + '-' + [guid]::NewGuid().ToString('D')), ('GraphRuntime-' + $h16 + 'x'), ('GraphRuntime-' + $h16 + '-' + ('a' * 32) + '-' + ('b' * 32)),
    ('GraphRuntime-' + $h16 + '-' + ('a' * 32) + '\..\..\outside'))) {
    $path = $install + '\' + $name + '\Microsoft.Graph.Authentication\2.41.0\Microsoft.Graph.Authentication.psd1'
    [IO.File]::WriteAllText((Join-Path $install 'graph-runtime.json'), (@{ ManifestPath = $path; Version = '2.41.0' } | ConvertTo-Json))
    try { Connect-CloudGraph -Config $config -UseCachedAuthentication; "NAME accepted $name" } catch { "NAME refused $name :: " + $_.Exception.Message }
}
'@)
    $powershellExe = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $childWork = Join-Path $scratch 'runtime-a'
    New-Item -ItemType Directory -Path $childWork -Force | Out-Null
    $childOut = @(& $powershellExe -NoProfile -ExecutionPolicy Bypass -File $childScript -Repo $engineRoot -Work $childWork 2>&1 | ForEach-Object { [string]$_ })

    Invoke-XferCase 'SEC-1 a reinstall runtime folder GraphRuntime-<sha16>-<guid> is accepted; wider names are not' {
        $runtime1 = @($childOut | Where-Object { $_ -like 'RUNTIME1 *' })
        $runtime2 = @($childOut | Where-Object { $_ -like 'RUNTIME2 *' })
        Assert ($runtime1.Count -eq 1 -and $runtime1[0] -match '^RUNTIME1 GraphRuntime-[0-9a-f]{16}\\') "Fresh install runtime: $($childOut -join ' | ')"
        Assert ($runtime2.Count -eq 1 -and $runtime2[0] -match '^RUNTIME2 GraphRuntime-[0-9a-f]{16}-[0-9a-f]{32}\\') "Reinstall runtime was not GraphRuntime-<sha16>-<guid>: $($childOut -join ' | ')"
        Assert ($childOut -contains 'CONNECT1 ok') "Fresh-install runtime was refused: $($childOut -join ' | ')"
        Assert ($childOut -contains 'CONNECT2 ok') "Reinstall runtime was refused: $(@($childOut | Where-Object { $_ -like 'CONNECT2*' }) -join ' | ')"
        $names = @($childOut | Where-Object { $_ -like 'NAME *' })
        Assert ($names.Count -eq 7) "Not every wider name was tried: $($childOut -join ' | ')"
        foreach ($line in $names) { Assert ($line -like 'NAME refused *Bundled Graph runtime path is invalid*') "A wider runtime name was accepted: $line" }
    }

    Invoke-XferCase 'Contract 5: after a connect the SDK retry count is set to 1 before any request; no error without the cmdlet' {
        $logLines = @($childOut | Where-Object { $_ -like 'LOG *' })
        Assert ($logLines.Count -ge 2) "No stub Graph log: $($childOut -join ' | ')"
        $firstSet = [Array]::IndexOf($logLines, 'LOG SET MaxRetry=1')
        $firstRequest = -1
        for ($i = 0; $i -lt $logLines.Count; $i++) { if ($logLines[$i] -like 'LOG REQUEST *') { $firstRequest = $i; break } }
        Assert ($firstSet -ge 0) "Set-MgRequestContext -MaxRetry 1 was not called: $($logLines -join ' | ')"
        Assert ($firstRequest -gt $firstSet) "A Graph request ran before the retry count was set: $($logLines -join ' | ')"
        Assert (@($logLines | Where-Object { $_ -eq 'LOG SET MaxRetry=1' }).Count -eq 2) "Not set after each connect: $($logLines -join ' | ')"
        $bareWork = Join-Path $scratch 'runtime-b'
        New-Item -ItemType Directory -Path $bareWork -Force | Out-Null
        $bare = @(& $powershellExe -NoProfile -ExecutionPolicy Bypass -File $childScript -Repo $engineRoot -Work $bareWork -NoRequestContext 2>&1 | ForEach-Object { [string]$_ })
        Assert ($bare -contains 'CONNECT1 ok') "Without Set-MgRequestContext the connect failed: $(@($bare | Where-Object { $_ -like 'CONNECT1*' }) -join ' | ')"
    }

    # -----------------------------------------------------------------------------------------
    # Cases through the real SDK and the stub.
    $sdk = Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Where-Object { $_.Version -eq [version]'2.41.0' } | Select-Object -First 1
    if ($null -eq $sdk) {
        Write-Host 'SKIP: Graph SDK 2.41.0 is not installed; the transfer cases through the SDK did not run.'
    }
    else {
        Import-Module $sdk.Path -ErrorAction Stop
        $server = Start-XferStub
        $XferStub = $server.Stub
        $b64 = { param([string]$Text) [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($Text)).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
        $expires = [int]([DateTimeOffset]::UtcNow.AddHours(1).ToUnixTimeSeconds())
        $jwt = (& $b64 '{"alg":"none","typ":"JWT"}') + '.' + (& $b64 ('{"aud":"https://graph.microsoft.com","tid":"11111111-1111-1111-1111-111111111111","upn":"user@example.invalid","scp":"Files.ReadWrite.All","exp":' + $expires + '}')) + '.c2ln'
        Microsoft.Graph.Authentication\Connect-MgGraph -AccessToken (ConvertTo-SecureString $jwt -AsPlainText -Force) -NoWelcome -ErrorAction Stop
        if ([string](Microsoft.Graph.Authentication\Get-MgContext).ContextScope -ne 'Process') { throw 'The fake-token Graph context is not process-scoped; stopping before any request.' }
        # What Connect-CloudGraph now does after a connect (contract 5, covered above).
        Microsoft.Graph.Authentication\Set-MgRequestContext -MaxRetry 1 -ErrorAction Stop | Out-Null

        $files = Join-Path $scratch 'files'
        New-Item -ItemType Directory -Path $files -Force | Out-Null
        # A folder chain that makes full paths longer than 259 characters.
        $longDir = $files + '\long'
        while ($longDir.Length -lt 250) { $longDir += '\Project folder [Rev A] 0123456789' }
        [void][IO.Directory]::CreateDirectory('\\?\' + $longDir)
        $longRelative = $longDir.Substring($files.Length + 1)

        Invoke-XferCase 'P1 simple PUT of a name with [ ] sends that file, not its sibling' {
            Reset-XferStub
            $dir = Join-Path $files 'plain'
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            $expected = New-XferFile ($dir + '\Drawing[1].bin') 3000 11
            $sibling = New-XferFile ($dir + '\Drawing1.bin') 3000 12
            $item = Add-XferItem 'P1A' 'Drawing[1].bin'
            $null = Send-CloudFile -DriveId 'D' -RelativePath 'plain\Drawing[1].bin' -LocalPath ($dir + '\Drawing[1].bin') -RemoteItem $item
            $sent = Get-XferUpload 'P1A'
            Assert ($sent.Count -eq 1 -and $sent[0].Kind -eq 'put') "Expected one simple PUT, got $($sent.Count)."
            Assert ($sent[0].Sha -eq $expected) "The cloud got other bytes (the sibling's: $($sent[0].Sha -eq $sibling))."
        }

        Invoke-XferCase 'P1 simple PUT from a folder named with [ ] and of a name with a backtick' {
            Reset-XferStub
            $dir = Join-Path $files 'Rev [A]'
            [void][IO.Directory]::CreateDirectory($dir)
            foreach ($case in @(@('P1B', 'plan[2].bin', 21), @('P1C', 'tick`s [x].bin', 22))) {
                $expected = New-XferFile ($dir + '\' + $case[1]) 2048 $case[2]
                $item = Add-XferItem $case[0] $case[1]
                $null = Send-CloudFile -DriveId 'D' -RelativePath ('Rev [A]\' + $case[1]) -LocalPath ($dir + '\' + $case[1]) -RemoteItem $item
                $sent = Get-XferUpload $case[0]
                Assert ($sent.Count -eq 1 -and $sent[0].Sha -eq $expected) "$($case[1]): the cloud did not get this file's bytes."
            }
        }

        Invoke-XferCase 'P1 simple PUT of a new item named with [ ] creates it with its own bytes' {
            Reset-XferStub
            $expected = New-XferFile ($files + '\new[3].bin') 1500 31
            $null = New-XferFile ($files + '\new3.bin') 1500 32
            $created = Send-CloudFile -DriveId 'D' -RelativePath 'new[3].bin' -LocalPath ($files + '\new[3].bin') -RemoteItem $null
            $sent = @($XferStub.Uploads)
            Assert ($sent.Count -eq 1 -and $sent[0].Name -eq 'new[3].bin' -and $sent[0].Sha -eq $expected -and $created.name -eq 'new[3].bin') "New item: $(@($sent | ForEach-Object { $_.Name + ' ' + $_.Sha }) -join ', ')"
        }

        Invoke-XferCase 'P1 simple PUT of a path over 259 characters with [ ] sends that file' {
            Reset-XferStub
            $leafPath = '\\?\' + $longDir + '\long[1].bin'
            Assert (($longDir + '\long[1].bin').Length -gt 259) 'The fixture path is not over 259 characters.'
            $expected = New-XferFile $leafPath 4096 41
            $null = New-XferFile ('\\?\' + $longDir + '\long1.bin') 4096 42
            $item = Add-XferItem 'P1D' 'long[1].bin'
            $null = Send-CloudFile -DriveId 'D' -RelativePath ($longRelative + '\long[1].bin') -LocalPath $leafPath -RemoteItem $item
            $sent = Get-XferUpload 'P1D'
            Assert ($sent.Count -eq 1 -and $sent[0].Sha -eq $expected) 'The cloud did not get the long-path file''s bytes.'
        }

        Invoke-XferCase 'P1/G3 a 21 MiB file named with [ ] on a path over 259 characters goes in chunks with its own bytes' {
            Reset-XferStub
            $leafPath = '\\?\' + $longDir + '\big [1].bin'
            $expected = New-XferFile $leafPath (21MB) 51
            $null = New-XferFile ('\\?\' + $longDir + '\big 1.bin') (21MB) 52
            $item = Add-XferItem 'P1E' 'big [1].bin'
            $null = Send-CloudFile -DriveId 'D' -RelativePath ($longRelative + '\big [1].bin') -LocalPath $leafPath -RemoteItem $item
            $sent = Get-XferUpload 'P1E'
            Assert ($sent.Count -eq 1 -and $sent[0].Kind -eq 'session') "Expected one upload session, got: $(@($sent | ForEach-Object Kind) -join ',')"
            Assert ($sent[0].Sha -eq $expected) 'The chunks did not carry this file''s bytes.'
            Assert ((Get-XferLog 'PUT' '/up/*').Count -eq 3) "Expected 3 chunks: $((Get-XferLog 'PUT' '/up/*').Range -join ', ')"
        }

        Invoke-XferCase 'G3 above 10 MiB uses an upload session; 10 MiB, small and zero-byte files stay one PUT' {
            Reset-XferStub
            $over = New-XferFile ($files + '\over.bin') (10MB + 1) 61
            $item = Add-XferItem 'G3A' 'over.bin'
            $null = Send-CloudFile -DriveId 'D' -RelativePath 'over.bin' -LocalPath ($files + '\over.bin') -RemoteItem $item
            $sent = Get-XferUpload 'G3A'
            Assert ($sent.Count -eq 1 -and $sent[0].Kind -eq 'session' -and $sent[0].Sha -eq $over) "10 MiB + 1 byte did not go through a session: $(@($sent | ForEach-Object Kind) -join ',')"
            $ranges = @((Get-XferLog 'PUT' '/up/*') | ForEach-Object Range)
            Assert (($ranges -join ',') -eq 'bytes 0-10485759/10485761,bytes 10485760-10485760/10485761') "Chunk ranges: $($ranges -join ',')"
            Assert ((Get-XferSessions)[0].IfMatch -eq $item.eTag) 'The update session lost If-Match.'
            foreach ($case in @(@('G3B', 'exact.bin', 10MB), @('G3C', 'small.bin', 700), @('G3D', 'empty.bin', 0))) {
                $expected = New-XferFile ($files + '\' + $case[1]) $case[2] 62
                $item = Add-XferItem $case[0] $case[1]
                $null = Send-CloudFile -DriveId 'D' -RelativePath $case[1] -LocalPath ($files + '\' + $case[1]) -RemoteItem $item
                $sent = Get-XferUpload $case[0]
                Assert ($sent.Count -eq 1 -and $sent[0].Kind -eq 'put' -and $sent[0].Length -eq $case[2] -and $sent[0].Sha -eq $expected) "$($case[1]) ($($case[2]) bytes) was not one exact PUT: $(@($sent | ForEach-Object { $_.Kind + ' ' + $_.Length }) -join ',')"
            }
        }

        Invoke-XferCase 'G4 a chunk whose connection was reset before the server kept it is sent again' {
            Reset-XferStub
            function Start-Sleep { param([double]$Seconds, [int]$Milliseconds) if ($Milliseconds) { [Threading.Thread]::Sleep([Math]::Min(200, $Milliseconds)) } }
            $expected = New-XferFile ($files + '\reset.bin') (10MB + 4096) 71
            $item = Add-XferItem 'G4A' 'reset.bin'
            [void]$XferStub.SessionPlan.Add(@{ AbortBeforeStoreAt = 0 })
            $null = Send-CloudFile -DriveId 'D' -RelativePath 'reset.bin' -LocalPath ($files + '\reset.bin') -RemoteItem $item
            $sent = Get-XferUpload 'G4A'
            $session = (Get-XferSessions)[0]
            Assert ($sent.Count -eq 1 -and $sent[0].Sha -eq $expected) 'The upload did not complete with this file''s bytes after a reset.'
            Assert ($session.Overlaps -eq 0 -and $session.Refused -eq 0) "A range was refused: overlaps $($session.Overlaps), refused $($session.Refused)."
        }

        Invoke-XferCase 'G4 a download whose connection was reset mid-body is fetched again' {
            Reset-XferStub
            function Start-Sleep { param([double]$Seconds, [int]$Milliseconds) if ($Milliseconds) { [Threading.Thread]::Sleep([Math]::Min(200, $Milliseconds)) } }
            $content = New-Object byte[] (300KB)
            (New-Object Random 72).NextBytes($content)
            $null = Add-XferItem 'G4B' 'remote.bin'
            $XferStub.Downloads['G4B'] = $content
            $XferStub.DownloadCuts['G4B'] = 1
            $dlDir = Join-Path $scratch 'dl'
            New-Item -ItemType Directory -Path $dlDir -Force | Out-Null
            $target = $dlDir + '\remote.bin.partial.tmp'
            Save-CloudRemoteContent -DriveId 'D' -RemoteItem ([pscustomobject]@{ id = 'G4B'; size = $content.Length }) -LocalPath $target
            Assert ((Get-XferSha ([IO.File]::ReadAllBytes($target))) -eq (Get-XferSha $content)) 'The downloaded file differs from the cloud content.'
            Assert ((Get-XferLog 'GET' '/dl/G4B').Count -eq 2) "Expected one retry of the download: $((Get-XferLog 'GET' '/dl/G4B').Count) requests."
        }

        Invoke-XferCase 'G5 a chunk whose response was lost after the server kept it is not sent again' {
            Reset-XferStub
            function Start-Sleep { param([double]$Seconds, [int]$Milliseconds) if ($Milliseconds) { [Threading.Thread]::Sleep([Math]::Min(200, $Milliseconds)) } }
            $expected = New-XferFile ($files + '\lost.bin') (21MB) 81
            $item = Add-XferItem 'G5A' 'lost.bin'
            [void]$XferStub.SessionPlan.Add(@{ AbortAfterStoreAt = 0 })
            $null = Send-CloudFile -DriveId 'D' -RelativePath 'lost.bin' -LocalPath ($files + '\lost.bin') -RemoteItem $item
            $session = (Get-XferSessions)[0]
            $sent = Get-XferUpload 'G5A'
            Assert ($sent.Count -eq 1 -and $sent[0].Sha -eq $expected) 'The upload did not complete with this file''s bytes.'
            Assert ($session.Overlaps -eq 0 -and $session.Refused -eq 0) "A range the server already had was sent again ($($session.Overlaps) overlaps)."
            Assert ($session.StatusReads -ge 1) 'The upload URL was not asked for its next expected range.'
            $ranges = @((Get-XferLog 'PUT' '/up/*') | ForEach-Object Range)
            Assert (($ranges -join ',') -eq 'bytes 0-10485759/22020096,bytes 10485760-20971519/22020096,bytes 20971520-22020095/22020096') "Chunk ranges: $($ranges -join ',')"
        }

        Invoke-XferCase 'G5 a 416 continues from the next range the server expects' {
            Reset-XferStub
            function Start-Sleep { param([double]$Seconds, [int]$Milliseconds) if ($Milliseconds) { [Threading.Thread]::Sleep([Math]::Min(200, $Milliseconds)) } }
            $bytes = New-Object byte[] (21MB)
            (New-Object Random 82).NextBytes($bytes)
            [IO.File]::WriteAllBytes($files + '\held.bin', $bytes)
            $held = New-Object byte[] (10MB)
            [Array]::Copy($bytes, $held, $held.Length)
            $item = Add-XferItem 'G5B' 'held.bin'
            [void]$XferStub.SessionPlan.Add(@{ PreData = $held })
            $null = Send-CloudFile -DriveId 'D' -RelativePath 'held.bin' -LocalPath ($files + '\held.bin') -RemoteItem $item
            $session = (Get-XferSessions)[0]
            $sent = Get-XferUpload 'G5B'
            Assert ($sent.Count -eq 1 -and $sent[0].Sha -eq (Get-XferSha $bytes)) 'The upload did not complete with this file''s bytes.'
            Assert ($session.Refused -eq 1) "Expected exactly one 416, got $($session.Refused)."
            $ranges = @((Get-XferLog 'PUT' '/up/*') | ForEach-Object Range)
            Assert (($ranges -join ',') -eq 'bytes 0-10485759/22020096,bytes 10485760-20971519/22020096,bytes 20971520-22020095/22020096') "Chunk ranges: $($ranges -join ',')"
        }

        Invoke-XferCase 'G5 a session that is gone (404) is started again once, then the upload gives up' {
            Reset-XferStub
            function Start-Sleep { param([double]$Seconds, [int]$Milliseconds) if ($Milliseconds) { [Threading.Thread]::Sleep([Math]::Min(200, $Milliseconds)) } }
            $expected = New-XferFile ($files + '\expired.bin') (21MB) 91
            $item = Add-XferItem 'G5C' 'expired.bin'
            [void]$XferStub.SessionPlan.Add(@{ GoneAfterChunks = 1 })
            $null = Send-CloudFile -DriveId 'D' -RelativePath 'expired.bin' -LocalPath ($files + '\expired.bin') -RemoteItem $item
            $sessions = Get-XferSessions
            $sent = Get-XferUpload 'G5C'
            Assert ($sessions.Count -eq 2 -and $sent.Count -eq 1 -and $sent[0].Sha -eq $expected) "Expected a second session to finish the upload: $($sessions.Count) sessions, $($sent.Count) uploads."
            Assert ($sessions[1].IfMatch -eq $item.eTag -and $sessions[1].Overlaps -eq 0) 'The second session lost If-Match or resent a range.'

            Reset-XferStub
            $item = Add-XferItem 'G5D' 'expired.bin'
            [void]$XferStub.SessionPlan.Add(@{ GoneAfterChunks = 1 })
            [void]$XferStub.SessionPlan.Add(@{ GoneAfterChunks = 1 })
            $failure = $null
            try { $null = Send-CloudFile -DriveId 'D' -RelativePath 'expired.bin' -LocalPath ($files + '\expired.bin') -RemoteItem $item } catch { $failure = $_ }
            Assert ($null -ne $failure -and (Get-CloudResponseStatus $failure.Exception) -eq 404) "A second gone session did not fail with 404: $failure"
            Assert ((Get-XferSessions).Count -eq 2 -and (Get-XferUpload 'G5D').Count -eq 0) "Sessions started: $((Get-XferSessions).Count)."
        }

        Invoke-XferCase 'G2 an update whose cloud eTag changed during the upload is cancelled before its last chunk and goes to review' {
            Reset-XferStub
            $null = New-XferFile ($files + '\model.bin') (21MB) 101
            $item = Add-XferItem 'G2A' 'model.bin'
            [void]$XferStub.SessionPlan.Add(@{ ETagAfterCreate = '"{G2A},7"' })
            $failure = $null
            try { $null = Send-CloudFile -DriveId 'D' -RelativePath 'model.bin' -LocalPath ($files + '\model.bin') -RemoteItem $item } catch { $failure = $_ }
            $session = (Get-XferSessions)[0]
            Assert ($null -ne $failure) 'The upload replaced a newer cloud version.'
            Assert (Test-LibraryReviewRequired ([string]$failure.Exception.Message)) "The failure does not go to review: $($failure.Exception.Message)"
            Assert ([string]$failure.Exception.Message -like '*Local and cloud versions both changed*') "Not the both-changed conflict: $($failure.Exception.Message)"
            Assert ($session.Cancelled -and -not $session.Committed -and (Get-XferUpload 'G2A').Count -eq 0) "Session cancelled $($session.Cancelled), committed $($session.Committed)."
            Assert ($XferStub.Items['G2A'].ETag -eq '"{G2A},7"') 'The newer cloud version was overwritten.'
            Assert (@((Get-XferLog 'PUT' '/up/*') | Where-Object { $_.Range -like '*-22020095/22020096' }).Count -eq 0) 'The last chunk was sent.'
        }

        Invoke-XferCase 'G6 when the SDK gives up on a 429 its Retry-After sets the shared throttle pause' {
            Reset-XferStub
            $script:CloudThrottleStore = $null
            $failure = $null
            $started = [DateTime]::UtcNow
            try { $null = Invoke-CloudGraph -Method GET -Uri 'https://graph.microsoft.com/v1.0/test/throttle' -MaxAttempts 1 } catch { $failure = $_ }
            Assert ($null -ne $failure -and (Get-CloudResponseStatus $failure.Exception) -eq 429) "Expected the SDK to give up with 429: $failure"
            $seconds = Get-CloudRetryAfterSeconds $failure.Exception
            Assert ($seconds -ge 1 -and $seconds -le 2) "Retry-After read from the SDK failure: $seconds s ($($failure.Exception.GetType().FullName))."
            $pause = (Get-CloudThrottleStore)['PauseUntilUtc']
            Assert ($pause -is [DateTime] -and $pause -gt $started) 'The shared throttle pause was not set.'
            Assert ((Get-XferLog 'GET' '/graph/v1.0/test/throttle').Count -eq 2) "The SDK did not stop after one retry: $((Get-XferLog 'GET' '/graph/v1.0/test/throttle').Count) requests."
        }

        Invoke-XferCase 'Stub saw only expected routes' {
            Assert ($XferStub.Errors.Count -eq 0) "Stub errors: $(@($XferStub.Errors) -join ' | ')"
        }
    }
}
finally {
    Stop-XferStub $server
    $env:LOCALAPPDATA = $savedLocalAppData
    Remove-Item -LiteralPath ('\\?\' + $scratch) -Recurse -Force -ErrorAction SilentlyContinue
}
$mgAfter = Get-XferMgSnapshot
if ($mgAfter -ne $mgBefore) { $script:XferFailed++; Write-Host 'FAIL: ~\.mg changed during the run.' }
else { Write-Host 'PASS: ~\.mg unchanged.' }
if ($script:XferFailed -gt 0) {
    Write-Host "FAIL: $($script:XferFailed) of $($script:XferPassed + $script:XferFailed) transfer cases failed."
    exit 1
}
Write-Host "PASS: $($script:XferPassed) transfer cases (stub on 127.0.0.1 only)."
exit 0
