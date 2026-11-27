<#
.SYNOPSIS
    Creates the fixture search roots for the self-test, from scratch, under -Root.
.DESCRIPTION
    Deletes -Root if present, then writes every fixture. Each top-level directory is one
    search root used by cases in Cases.psd1. Must stay Windows PowerShell 5.1-compatible.
#>
[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$Root)

$ErrorActionPreference = 'Stop'

if (Test-Path -LiteralPath $Root) {
    # Undo leftover run-time fixtures first: 5.1's Remove-Item -Recurse follows junctions.
    & (Join-Path $PSScriptRoot 'New-RuntimeFixtures.ps1') -Root $Root -Remove | ForEach-Object { Write-Warning "run-time fixture not undone: $_" }
    Remove-Item -LiteralPath $Root -Recurse -Force
}
[void][IO.Directory]::CreateDirectory($Root)

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# Write a UTF-8 (no BOM) text file at a '/'-separated path relative to -Root.
function Write-Fixture([string]$Relative, [string]$Text) {
    $full = $Root
    foreach ($part in ($Relative -split '/')) { $full = Join-Path $full $part }
    $dir = Split-Path -Parent $full
    if (-not (Test-Path -LiteralPath $dir)) { [void][IO.Directory]::CreateDirectory($dir) }
    [IO.File]::WriteAllText($full, $Text, $utf8NoBom)
}

# basic: one hit, one non-hit
Write-Fixture 'basic/hit.txt' "first line`nthe quick brown fox`nlast line`n"
Write-Fixture 'basic/miss.txt' "nothing to see here`n"

# nested: hits at several depths, plus a non-hit deep down
Write-Fixture 'nested/top.txt' "needle at the top`n"
Write-Fixture 'nested/a/mid.txt' "a needle in the middle`n"
Write-Fixture 'nested/a/b/c/deep.txt' "deep down`nthere is a needle`n"
Write-Fixture 'nested/a/b/none.txt' "no match here`n"

# repeat: the term on many lines of one file
Write-Fixture 'repeat/many.txt' (("needle`n" * 50) + "needle needle needle`n")

# literal: terms with regex and wildcard metacharacters, plus bait files that would match if the term were a pattern
Write-Fixture 'literal/regex.txt' "say a.c*(x) now`n"
Write-Fixture 'literal/regex-bait.txt' "abccx`n"
Write-Fixture 'literal/wildcard.txt' "x[ab]?y`n"
Write-Fixture 'literal/wildcard-bait.txt' "a1`n"

# unicode-name: a hit whose file name has non-ASCII letters (output encoding round trip)
Write-Fixture ('unicode-name/r' + [char]0xE4 + 'ksm' + [char]0xF6 + 'rg' + [char]0xE5 + 's.txt') "needle`n"

# owner: Word's ~$ owner/lock file (holds the term, but must be ignored silently) beside a real hit
Write-Fixture 'owner/report.txt' "needle`n"
Write-Fixture 'owner/~$report.docx' "needle`n"

# links, junctions: run-time directory links (New-RuntimeFixtures.ps1) add <root>/sub/loop -> <root> (a loop)
# and <root>/outside -> links-target; neither may be followed. Symbolic links in links, junctions in junctions.
Write-Fixture 'links/real.txt' "needle`n"
Write-Fixture 'links/sub/plain.txt' "nothing here`n"
Write-Fixture 'junctions/real.txt' "needle`n"
Write-Fixture 'junctions/sub/plain.txt' "nothing here`n"
Write-Fixture 'links-target/outside.txt' "needle`n"

# dangling: on Unix a run-time link dangling/broken.txt points nowhere (an unreadable file); ok.txt is a hit
Write-Fixture 'dangling/ok.txt' "needle`n"

# hidden: dot names are hidden on Unix (Windows hidden/system attributes are set at run time on attrs/)
Write-Fixture 'hidden/.dotfile.txt' "needle`n"
Write-Fixture 'hidden/.dotdir/inner.txt' "needle`n"

# include: -Include patterns against file names (case-insensitive), at any depth
Write-Fixture 'include/a.sps' "needle`n"
Write-Fixture 'include/b.txt' "needle`n"
Write-Fixture 'include/c.log' "needle`n"
Write-Fixture 'include/b.txt.bak' "needle`n"
Write-Fixture 'include/sub/d.SPS' "needle`n"

# Windows-only roots; New-RuntimeFixtures.ps1 adds what a zip cannot carry.
# attrs: hidden / system / both on files, hidden on a directory
Write-Fixture 'attrs/hidden.txt' "needle`n"
Write-Fixture 'attrs/system.txt' "needle`n"
Write-Fixture 'attrs/both.txt' "needle`n"
Write-Fixture 'attrs/hiddendir/inner.txt' "needle`n"
# denied: secret.txt (file) and locked (directory) are made unreadable for the current user
Write-Fixture 'denied/open.txt' "needle`n"
Write-Fixture 'denied/secret.txt' "needle`n"
Write-Fixture 'denied/locked/inner.txt' "needle`n"
# longpath: a file with a ~300-character path goes under longpath/deep; after.txt shows the search goes on
Write-Fixture 'longpath/after.txt' "needle`n"
