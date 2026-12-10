param([string]$SourceRoot = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'

# Static checks that encode mistakes which slipped into this product more than once.
# Every failure is collected and printed as FAIL: <file>:<line> <what>; any failure makes the run exit non-zero.
$failures = New-Object System.Collections.Generic.List[string]
function Add-Failure([string]$File, [int]$Line, [string]$What) { $failures.Add("FAIL: ${File}:$Line $What") }
function Test-LineRegex([string]$Name, [string[]]$Lines, [string]$Pattern, [string]$What, [scriptblock]$Allow = $null) {
    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i] -match $Pattern) {
            if ($Allow -and (& $Allow $Lines[$i])) { continue }
            Add-Failure $Name ($i + 1) "$What :: $($Lines[$i].Trim())"
        }
    }
}

$skipFolders = 'dist', 'tools', 'graphify-out', '.claude', '.git'
$latin1 = [Text.Encoding]::GetEncoding(28591)
$utf8 = New-Object Text.UTF8Encoding($false)
$testsRoot = Join-Path $SourceRoot 'tests'
$scanFolders = @($SourceRoot, $testsRoot) | Where-Object { (Test-Path -LiteralPath $_) -and ($skipFolders -notcontains (Split-Path -Leaf $_)) }

$psFiles = @($scanFolders | ForEach-Object { Get-ChildItem -LiteralPath $_ -Filter '*.ps1' -File })
$textFiles = @($scanFolders | ForEach-Object { foreach ($ext in '*.ps1', '*.cs', '*.md', '*.json', '*.cmd') { Get-ChildItem -LiteralPath $_ -Filter $ext -File } })
$csFiles = @(Get-ChildItem -LiteralPath $SourceRoot -Filter '*.cs' -File)

function Get-DisplayName($File) { $File.FullName.Substring($SourceRoot.TrimEnd('\').Length).TrimStart('\') }

# 10 needs the strings built in pieces so this file does not match itself.
$privateWords = @(('AES' + '-VN'), ('LOCAL' + 'SER'), ('warra' + 'mali'))

foreach ($file in $psFiles) {
    $name = Get-DisplayName $file
    $bytes = [IO.File]::ReadAllBytes($file.FullName)
    $hasBom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
    $text = if ($hasBom) { $utf8.GetString($bytes, 3, $bytes.Length - 3) } else { $latin1.GetString($bytes) }
    $lines = $text -split "`r?`n"

    # 1. Parses cleanly.
    $tokens = $null; $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
    foreach ($e in $errors) { Add-Failure $name $e.Extent.StartLineNumber "parse error: $($e.Message)" }

    # 2. BOM-less files must be pure ASCII (PowerShell 5.1 reads them as ANSI).
    if (-not $hasBom) {
        $line = 1
        for ($i = 0; $i -lt $bytes.Length; $i++) {
            if ($bytes[$i] -eq 10) { $line++ }
            elseif ($bytes[$i] -gt 127) { Add-Failure $name $line 'non-ASCII byte in a file without a UTF-8 BOM'; break }
        }
    }

    # 3. Empty trim set (a lost backslash). 4. Single-backslash split regex.
    Test-LineRegex $name $lines 'Trim(End|Start)\(\s*''''\s*\)' 'empty trim character set'
    Test-LineRegex $name $lines '-split\s+''\\''' "-split with a single backslash regex (use '\\')"

    # 5. JSON must be read through UTF-8 readers.
    $leaf = $file.Name
    $jsonRead = 'Get-Content\b.*-Raw\s*\|\s*ConvertFrom-Json'
    if ($leaf -in 'MultiLibrarySync.ps1', 'OneDriveCloudBackup.ps1', 'Manage-OneDriveSyncMonitorUi.ps1') {
        Test-LineRegex $name $lines $jsonRead 'Get-Content -Raw | ConvertFrom-Json (use Read-LibraryJson / ReadAllText)'
    }
    elseif ($leaf -eq 'OneDriveSyncMonitor.ps1') {
        Test-LineRegex $name $lines $jsonRead 'Get-Content -Raw | ConvertFrom-Json outside monitor-written files' { param($l) $l -match 'config|\$ConfigPath|\$StatePath|\$versionFile|\$recoveryPath|\$path' }
    }

    if ($leaf -in 'MultiLibrarySync.ps1', 'OneDriveCloudBackup.ps1') {
        # 6. Quadratic dedupe. 7. Join-Path / Split-Path on paths that may carry the long-path prefix.
        Test-LineRegex $name $lines '^(?!\s*#).*Select-Object\b.*-Unique\b' 'Select-Object -Unique is quadratic (use a HashSet)'
        Test-LineRegex $name $lines '(Join|Split)-Path\b[^|;]*\$(fullPath|temporary|backup)\b' 'Join-Path/Split-Path on a path that may carry the long-path prefix'
    }
}

# 8. Release consistency.
$versionPath = Join-Path $SourceRoot 'version.json'
if (-not (Test-Path -LiteralPath $versionPath)) { Add-Failure 'version.json' 1 'missing' }
else {
    $version = [string](([IO.File]::ReadAllText($versionPath, $utf8) | ConvertFrom-Json).version)
    if ($version -notmatch '^\d+\.\d+\.\d+$') { Add-Failure 'version.json' 1 "version '$version' is not X.Y.Z" }
    $releases = @(Get-ChildItem -LiteralPath $SourceRoot -Filter 'RELEASE-v*.md' -File)
    if ($releases.Count -ne 1) { Add-Failure 'RELEASE-v*.md' 1 "expected exactly one release notes file, found $($releases.Count)" }
    elseif ($releases[0].Name -cne "RELEASE-v$version.md") { Add-Failure $releases[0].Name 1 "does not match version.json version $version" }
}

# 9. C# 5 only.
$csRules = @(
    @('(^|[\s(,+=:?\[{!&|])\$@?"', 'interpolated string'),
    @('[\w\)\]]\?\.[A-Za-z_]', 'null-conditional operator'),
    @('\bnameof\(', 'nameof'),
    @('^\s*(public|private|internal|protected|static).*\)\s*=>', 'expression-bodied member'),
    @('\bout var\s', 'out var'))
foreach ($file in $csFiles) {
    $lines = [IO.File]::ReadAllLines($file.FullName, $utf8)
    foreach ($rule in $csRules) { Test-LineRegex (Get-DisplayName $file) $lines $rule[0] "not C# 5: $($rule[1])" }
}

# 10. No private deployment details.
foreach ($file in $textFiles) {
    $lines = [IO.File]::ReadAllLines($file.FullName, $utf8)
    foreach ($word in $privateWords) { Test-LineRegex (Get-DisplayName $file) $lines ('(?i)' + [regex]::Escape($word)) 'private deployment detail' }
}

if ($failures.Count -gt 0) {
    $failures | ForEach-Object { Write-Host $_ }
    throw "$($failures.Count) static check failure(s)."
}
Write-Host "PASS: static checks ($($psFiles.Count) scripts, $($csFiles.Count) C# files)"
