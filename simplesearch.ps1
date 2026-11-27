<#
.SYNOPSIS
    Lists every file under a directory that contains a piece of text.
.DESCRIPTION
    Searches the search root recursively and prints the full path of every hit (a file containing
    the search term within one line), one per line, on stdout. Letter case is ignored and the search
    term is taken literally. Hidden and system files are searched; Word's ~$ owner files are ignored.
    Junctions and symbolic links to directories (and other directory links, such as DFS links and
    OneDrive folders) are not followed; they are listed as skipped items.

    Anything that could not be searched is listed on stderr as a skipped item, and the search carries on:
        skipped <file|directory> (<reason>): <full path>

    Exit codes: 0 = at least one hit, 1 = no hit, 2 = error.

    Usage:  simplesearch.ps1 [-Path] <search root> [-Term] <search term> [-Include <patterns>]
            simplesearch.ps1 -Version

    -Path     The search root: the directory to search, including all subdirectories. A local path or a
              UNC path (\\server\share\dir).
    -Term     The search term: literal text to look for. Letter case is ignored.
    -Include  Search only files whose names match one of these wildcard patterns (* and ?), separated
              by commas. Letter case is ignored. Other files are neither searched nor reported.
    -Version  Print the tool version and exit.
.EXAMPLE
    .\simplesearch.ps1 C:\data "quick brown"
    Lists every file under C:\data containing "quick brown".
.EXAMPLE
    .\simplesearch.ps1 \\server\share\project "quick brown" -Include *.sps,*.txt
    Searches only SPSS syntax and text files under a network share.
.EXAMPLE
    .\simplesearch.ps1 C:\data "quick brown" | Out-File hits.txt
    Saves the list of hits to a file.
.EXAMPLE
    .\simplesearch.ps1 -Version
#>
# No param() block: arguments are parsed by hand from $args (Read-Arguments), so that every bad command
# line exits 2. PowerShell's own binder fails before the script runs and exits 1, which reads as "no hit";
# and in a non-advanced script every declared parameter is positional, so a stray third argument
# (an unquoted two-word term) would silently become -Include. See docs/adr/0002.

$ErrorActionPreference = 'Stop'

$ToolVersion = '0.1.0'

# Errors go to stderr as one plain line (no PowerShell error record formatting), then exit 2.
function Exit-WithError([string]$Message) {
    [Console]::Error.WriteLine("simplesearch: $Message")
    exit 2
}

# Skipped item on stderr: 'skipped <file|directory> (<reason>): <full path>'. The search carries on.
function Write-SkippedItem([string]$Kind, [string]$Reason, [string]$ItemPath) {
    [Console]::Error.WriteLine("skipped $Kind ($Reason): $ItemPath")
}

# Short reason for a skipped item, from the error that made it unreadable.
function Get-SkipReason([System.Management.Automation.ErrorRecord]$ErrorRecord, [string]$Kind, [string]$ItemPath) {
    $e = $ErrorRecord.Exception
    # Method calls from PowerShell wrap the .NET exception.
    while ($e -is [System.Management.Automation.MethodInvocationException] -and $e.InnerException) { $e = $e.InnerException }
    if ($e -is [UnauthorizedAccessException] -or $e -is [System.Security.SecurityException]) { return 'access denied' }
    if ($e -is [System.IO.PathTooLongException]) { return 'path too long' }
    if ($e -is [System.IO.FileNotFoundException] -or $e -is [System.IO.DirectoryNotFoundException]) {
        # Windows PowerShell 5.1 is not long-path aware: Win32 answers 'not found' for a path at or over
        # MAX_PATH (260; 248 for a directory) that the walker just listed (seen on Server 2019).
        $limit = 260
        if ($Kind -eq 'directory') { $limit = 248 }
        if ([Environment]::OSVersion.Platform -eq 'Win32NT' -and $ItemPath.Length -ge $limit) { return 'path too long' }
        return 'not found'
    }
    # Parentheses would end the reason early for anyone parsing the line; keep it on one line.
    return (($e.Message -replace '[\r\n]+', ' ').Trim() -replace '\(', '[' -replace '\)', ']')
}

function Test-FileContainsTerm([string]$FilePath, [string]$SearchTerm) {
    # Shared read/write/delete: a file another program has open (e.g. a log being written) can still be read.
    $stream = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read,
        ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
    $reader = New-Object System.IO.StreamReader($stream, (New-Object System.Text.UTF8Encoding($false)), $true)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line.IndexOf($SearchTerm, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
        }
        return $false
    }
    finally { $reader.Dispose() }
}

# -Include patterns: each argument may itself hold comma-separated patterns ('-File' passes '*.a,*.b' as one string).
function ConvertTo-NamePattern([string[]]$Patterns) {
    foreach ($arg in $Patterns) {
        foreach ($p in ($arg -split ',')) {
            $p = $p.Trim()
            # Culture-invariant, like the matcher: case rules must not differ between 5.1 and pwsh 7 or by culture.
            $options = [System.Management.Automation.WildcardOptions]::IgnoreCase -bor [System.Management.Automation.WildcardOptions]::CultureInvariant
            if ($p) { New-Object System.Management.Automation.WildcardPattern($p, $options) }
        }
    }
}

function Test-NameIncluded([string]$Name, $NamePatterns) {
    if ($NamePatterns.Count -eq 0) { return $true }
    foreach ($p in $NamePatterns) { if ($p.IsMatch($Name)) { return $true } }
    return $false
}

# Walker: lists the full paths of the files to search under the search root, one directory at a time on an
# explicit stack. Not Get-ChildItem -Recurse / EnumerateFiles(AllDirectories): on .NET Framework those follow
# junctions and stop at the first access-denied error. Hidden and system items are included (.NET does not
# filter them). Paths are built as strings, not read from FullName: on .NET Framework a path over 260
# characters can throw there, outside any per-item error handling.
function Get-CandidateFile([string]$RootPath, $NamePatterns) {
    $stack = New-Object 'System.Collections.Generic.Stack[string]'
    $stack.Push($RootPath)
    while ($stack.Count -gt 0) {
        $dirPath = $stack.Pop()
        # A whole directory at a time: either it is listed, or it is one skipped item.
        try { $entries = (New-Object System.IO.DirectoryInfo($dirPath)).GetFileSystemInfos() }
        catch { Write-SkippedItem 'directory' (Get-SkipReason $_ 'directory' $dirPath) $dirPath; continue }
        $subdirs = New-Object 'System.Collections.Generic.List[string]'
        foreach ($entry in $entries) {
            $entryPath = [System.IO.Path]::Combine($dirPath, $entry.Name)
            if ($entry -is [System.IO.DirectoryInfo]) {
                # Directory reparse points are never followed (no loops, nothing outside the search root), but
                # reported: .NET Framework cannot tell a junction or symbolic link from a DFS link or a OneDrive folder.
                if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { Write-SkippedItem 'directory' 'link, not followed' $entryPath }
                else { $subdirs.Add($entryPath) }
                continue
            }
            # Word's ~$ owner (lock) files: ignored silently.
            if ($entry.Name.StartsWith('~$', [StringComparison]::Ordinal)) { continue }
            if (Test-NameIncluded $entry.Name $NamePatterns) { $entryPath }
        }
        # Pushed in reverse so subdirectories are searched in listing order.
        for ($i = $subdirs.Count - 1; $i -ge 0; $i--) { $stack.Push($subdirs[$i]) }
    }
}

# Parses the command line like PowerShell would for this script: -Path and -Term by name or by position
# (in that order), -Include <patterns>, -Version; names in any letter case, also as -Name:value.
# Only these exact names are parameters; any other argument is a value (so a term may start with '-').
$ParameterNames = @{ path = 'Path'; term = 'Term'; include = 'Include'; version = 'Version' }

# '-Name' or '-Name:value' for one of $ParameterNames (any letter case) -> @{ Name; HasInline; Inline }, else $null.
function Get-ParameterToken($Arg) {
    if (-not ($Arg -is [string]) -or $Arg -notmatch '^-([A-Za-z]+)(:(.*))?$') { return $null }
    $name = $ParameterNames[$Matches[1].ToLowerInvariant()]
    if (-not $name) { return $null }
    return @{ Name = $name; HasInline = [bool]$Matches[2]; Inline = $Matches[3] }
}

function Read-Arguments([object[]]$Arguments) {
    $parsed = @{ Path = $null; Term = $null; Include = $null; Version = $false }
    $named = @{}
    $extra = @()
    $i = 0
    while ($i -lt $Arguments.Count) {
        $arg = $Arguments[$i]
        $i++
        $token = Get-ParameterToken $arg
        if (-not $token) { $extra += , $arg; continue }
        $name = $token.Name
        $hasInline = $token.HasInline
        $inline = $token.Inline
        if ($named.ContainsKey($name)) { Exit-WithError "-$name given more than once" }
        $named[$name] = $true
        if ($name -eq 'Version') {
            if ($hasInline -and $inline) { Exit-WithError "-Version takes no value" }
            $parsed.Version = $true
            continue
        }
        if ($hasInline -and $inline) { $value = $inline }
        elseif ($i -lt $Arguments.Count -and -not (Get-ParameterToken $Arguments[$i])) {
            $value = $Arguments[$i]
            $i++
        }
        else { Exit-WithError "-$name needs a value" }
        if ($name -eq 'Include') { $parsed.Include = @($value | ForEach-Object { [string]$_ }); continue }
        if ($value -is [array]) { Exit-WithError "-$name takes one value, not a list" }
        $parsed[$name] = [string]$value
    }
    # Positional values fill -Path, then -Term, whichever was not given by name.
    foreach ($name in @('Path', 'Term')) {
        if ($named.ContainsKey($name) -or $extra.Count -eq 0) { continue }
        $value = $extra[0]
        $extra = @($extra | Select-Object -Skip 1)
        if ($value -is [array]) { Exit-WithError "the $($name.ToLowerInvariant()) takes one value, not a list" }
        $parsed[$name] = [string]$value
        $named[$name] = $true
    }
    if ($extra.Count -gt 0) { Exit-WithError "unexpected argument(s): $($extra -join ' ')" }
    return $parsed
}

$cli = Read-Arguments $args
$Path = $cli.Path
$Term = $cli.Term
$Version = $cli.Version

if ($Version) {
    if ($Path -or $Term) { Exit-WithError '-Version cannot be combined with a search' }
    Write-Output "simplesearch $ToolVersion"
    exit 0
}

if ([string]::IsNullOrEmpty($Path)) { Exit-WithError 'no search root given' }
if ([string]::IsNullOrEmpty($Term)) { Exit-WithError 'the search term is empty' }

# Resolved through PowerShell (relative to the current location, PSDrives), and only on the file system.
$rootPath = $null
try {
    $resolved = Resolve-Path -LiteralPath $Path
    if ($resolved.Provider.Name -eq 'FileSystem' -and (Test-Path -LiteralPath $resolved.ProviderPath -PathType Container)) {
        $rootPath = $resolved.ProviderPath
    }
}
catch { }
if (-not $rootPath) { Exit-WithError "search root not found: $Path" }

$namePatterns = @()
if ($null -ne $cli.Include) {
    $namePatterns = @(ConvertTo-NamePattern $cli.Include)
    if ($namePatterns.Count -eq 0) { Exit-WithError '-Include has no pattern' }
    # An invalid pattern (e.g. an unclosed '[') only fails when used; fail before the search instead.
    try { foreach ($p in $namePatterns) { [void]$p.IsMatch('') } }
    catch { Exit-WithError "invalid -Include pattern: $($_.Exception.Message)" }
}

try {
    $script:hitCount = 0
    Get-CandidateFile $rootPath $namePatterns | ForEach-Object {
        $file = $_
        try { $isHit = Test-FileContainsTerm $file $Term }
        catch { Write-SkippedItem 'file' (Get-SkipReason $_ 'file' $file) $file; return }
        if ($isHit) {
            Write-Output $file
            $script:hitCount++
        }
    }
}
catch {
    # Anything unexpected must not look like "no hit" (exit 1).
    Exit-WithError $_.Exception.Message
}

if ($script:hitCount -gt 0) { exit 0 }
exit 1
