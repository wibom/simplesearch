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

if (Test-Path -LiteralPath $Root) { Remove-Item -LiteralPath $Root -Recurse -Force }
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
