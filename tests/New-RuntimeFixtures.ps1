<#
.SYNOPSIS
    Creates, or with -Remove undoes, the fixtures that cannot ship in the bundle's zip.
.DESCRIPTION
    Runs on the machine under test, after New-Fixtures.ps1 (or the bundle's prebuilt fixtures) filled -Root.
    All platforms: symbolic links to directories (on Windows only with the privilege to create them).
    Unix only: a dangling file link (an unreadable file).
    Windows only: junctions, hidden/system attributes, access-denied file and directory, a path over 260 characters.
    Prints one plain line per thing it could not create (the runner shows them as notes) and carries on; once
    the long file is in place on Windows, also one 'long path probe:' line (LongPathsEnabled, plain and \\?\ reads of the long file).
    -Remove restores ACLs, removes links and shortens the long path, so that a plain recursive delete of
    -Root works afterwards (Windows PowerShell 5.1's Remove-Item -Recurse follows junctions).
    Must stay Windows PowerShell 5.1-compatible.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Root,
    [switch]$Remove
)

$ErrorActionPreference = 'Stop'

$onWindows = [Environment]::OSVersion.Platform -eq 'Win32NT'

# '/'-separated path relative to -Root -> full path.
function Get-FixturePath([string]$Relative) {
    $full = $Root
    foreach ($part in ($Relative -split '/')) { $full = Join-Path $full $part }
    return $full
}

# Directory links: link -> target, both relative to -Root. Each root gets a loop back to itself and a link out.
$directoryLinks = @(
    @{ Link = 'links/sub/loop'; Target = 'links'; Kind = 'SymbolicLink' }
    @{ Link = 'links/outside'; Target = 'links-target'; Kind = 'SymbolicLink' }
    @{ Link = 'junctions/sub/loop'; Target = 'junctions'; Kind = 'Junction' }
    @{ Link = 'junctions/outside'; Target = 'links-target'; Kind = 'Junction' }
)
$deniedItems = @('denied/secret.txt', 'denied/locked')
$longParent = 'longpath/deep'

function Get-CurrentUserSid { return [Security.Principal.WindowsIdentity]::GetCurrent().User.Value }

# Native tools: errors are judged by exit code. Under 'Stop', 5.1 would throw on their first stderr line instead.
function Invoke-Icacls([string[]]$Arguments) {
    $ErrorActionPreference = 'Continue'
    $out = & icacls.exe @Arguments 2>&1
    if ($LASTEXITCODE -ne 0) { throw "icacls $($Arguments -join ' '): $out" }
}

function New-Links {
    foreach ($l in $directoryLinks) {
        if ($l.Kind -eq 'Junction' -and -not $onWindows) { continue }
        try { [void](New-Item -ItemType $l.Kind -Path (Get-FixturePath $l.Link) -Value (Get-FixturePath $l.Target)) }
        catch { Write-Output "$($l.Kind) $($l.Link) not created (the case for it tests less): $($_.Exception.Message)" }
    }
    if (-not $onWindows) {
        # New-Item refuses a missing target; .NET does not.
        try { [void][IO.File]::CreateSymbolicLink((Get-FixturePath 'dangling/broken.txt'), (Get-FixturePath 'dangling/no-such-file.txt')) }
        catch { Write-Output "dangling link not created: $($_.Exception.Message)" }
    }
}

function Remove-Links {
    $links = @($directoryLinks | ForEach-Object { $_.Link }) + @('dangling/broken.txt')
    foreach ($rel in $links) {
        $p = Get-FixturePath $rel
        $item = Get-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue
        if (-not $item) { continue }
        # A directory link is removed as an empty directory: the link goes, the target stays untouched.
        if ($onWindows) { [IO.Directory]::Delete($p, $false) } else { Remove-Item -LiteralPath $p -Force }
    }
}

function Set-Attributes {
    $hidden = [IO.FileAttributes]::Hidden
    $system = [IO.FileAttributes]::System
    $set = @(
        @{ Path = 'attrs/hidden.txt'; Attributes = $hidden }
        @{ Path = 'attrs/system.txt'; Attributes = $system }
        @{ Path = 'attrs/both.txt'; Attributes = $hidden -bor $system }
        @{ Path = 'attrs/hiddendir'; Attributes = [IO.FileAttributes]::Directory -bor $hidden }
    )
    foreach ($s in $set) {
        try { [IO.File]::SetAttributes((Get-FixturePath $s.Path), $s.Attributes) }
        catch { Write-Output "attributes on $($s.Path) not set: $($_.Exception.Message)" }
    }
}

# Deny the current user read data (file) / list folder (directory). The owner can always undo it.
function Set-Denied {
    $sid = Get-CurrentUserSid
    foreach ($rel in $deniedItems) {
        try { Invoke-Icacls @((Get-FixturePath $rel), '/deny', "*${sid}:(RD)") }
        catch { Write-Output "access to $rel not denied: $($_.Exception.Message)" }
    }
}

function Remove-Denied {
    $sid = Get-CurrentUserSid
    foreach ($rel in $deniedItems) {
        $p = Get-FixturePath $rel
        if (Test-Path -LiteralPath $p) { Invoke-Icacls @($p, '/remove:d', "*$sid") }
    }
}

# One line for the report: the machine's LongPathsEnabled setting and whether this PowerShell reads the long
# file plainly and through a \\?\ prefix (open question 4 of the research note).
function Get-LongPathProbe([string]$File) {
    $enabled = 'unset'
    try {
        $fs = Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem' -Name LongPathsEnabled -ErrorAction Stop
        $enabled = $fs.LongPathsEnabled
    }
    catch { }
    $reads = foreach ($p in @($File, ('\\?\' + $File))) {
        try { [void][IO.File]::ReadAllText($p); 'ok' }
        catch {
            # PowerShell wraps .NET method exceptions in MethodInvocationException.
            $e = $_.Exception
            if ($e.InnerException) { $e = $e.InnerException }
            'failed [{0}]' -f $e.GetType().Name
        }
    }
    return 'long path probe: LongPathsEnabled={0}; {1}-char path: plain read {2}, \\?\ read {3}' -f $enabled, $File.Length, $reads[0], $reads[1]
}

# longpath/deep/<pad>/<name>.txt with a full path of about 300 characters. Each step stays creatable on
# Windows PowerShell 5.1 (directory < 248), and robocopy, which handles long paths itself, puts the file in place.
function New-LongPath {
    $parent = Get-FixturePath $longParent
    # Staged under a short temp path, so the staged file's own path stays well under 260 characters.
    $stage = Join-Path ([IO.Path]::GetTempPath()) ('ss-lp-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    try {
        [void][IO.Directory]::CreateDirectory($parent)
        $padLength = [Math]::Max(1, 200 - $parent.Length - 1)
        $dir = Join-Path $parent ('p' * $padLength)
        $nameLength = [Math]::Min(200, [Math]::Max(1, 300 - $dir.Length - 1 - 4))
        [void][IO.Directory]::CreateDirectory($stage)
        $name = ('f' * $nameLength) + '.txt'
        [IO.File]::WriteAllText((Join-Path $stage $name), "needle`n")
        $ErrorActionPreference = 'Continue'  # see Invoke-Icacls
        $out = & robocopy.exe $stage $dir /E /NFL /NDL /NJH /NJS /NP 2>&1
        $ErrorActionPreference = 'Stop'
        if ($LASTEXITCODE -ge 8) { throw "robocopy exit $LASTEXITCODE`: $out" }
        Write-Output (Get-LongPathProbe (Join-Path $dir $name))
    }
    catch { Write-Output "long path not created: $($_.Exception.Message)" }
    finally { if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force } }
}

# Moves the padded directory up, so every path under it is short enough to delete on 5.1.
function Remove-LongPath {
    $parent = Get-FixturePath $longParent
    if (-not (Test-Path -LiteralPath $parent)) { return }
    foreach ($dir in [IO.Directory]::GetDirectories($parent)) {
        [IO.Directory]::Move($dir, (Join-Path $Root ('lp-' + [guid]::NewGuid().ToString('N').Substring(0, 8))))
    }
}

if ($Remove) {
    if (-not (Test-Path -LiteralPath $Root)) { return }
    $steps = @('Remove-Links')
    if ($onWindows) { $steps += 'Remove-Denied', 'Remove-LongPath' }
    # Every step is tried, so one failure does not leave the rest in place.
    foreach ($step in $steps) {
        try { & $step } catch { Write-Output "${step}: $($_.Exception.Message)" }
    }
    return
}

New-Links
if ($onWindows) {
    Set-Attributes
    Set-Denied
    New-LongPath
}
