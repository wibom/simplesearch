<#
.SYNOPSIS
    Lists every file under a directory that contains a piece of text.
.DESCRIPTION
    Searches the search root recursively and prints the full path of every hit (a file containing
    the search term within one line), one per line, on stdout. Letter case is ignored and the search
    term is taken literally.

    Exit codes: 0 = at least one hit, 1 = no hit, 2 = error.
.PARAMETER Path
    The search root: the directory to search, including all subdirectories.
.PARAMETER Term
    The search term: literal text to look for. Letter case is ignored.
.PARAMETER Version
    Print the tool version and exit.
.EXAMPLE
    .\simplesearch.ps1 C:\data "quick brown"
    Lists every file under C:\data containing "quick brown".
.EXAMPLE
    .\simplesearch.ps1 C:\data "quick brown" | Out-File hits.txt
    Saves the list of hits to a file.
.EXAMPLE
    .\simplesearch.ps1 -Version
#>
# Deliberately not an advanced script ([CmdletBinding]/[Parameter]): binding errors there exit 1,
# which would read as "no hit". Unknown or extra arguments land in $args and are rejected below.
param(
    [string]$Path,
    [string]$Term,
    [switch]$Version
)

$ErrorActionPreference = 'Stop'

$ToolVersion = '0.1.0'

# Errors go to stderr as one plain line (no PowerShell error record formatting), then exit 2.
function Exit-WithError([string]$Message) {
    [Console]::Error.WriteLine("simplesearch: $Message")
    exit 2
}

function Test-FileContainsTerm([string]$FilePath, [string]$SearchTerm) {
    $reader = New-Object System.IO.StreamReader($FilePath, (New-Object System.Text.UTF8Encoding($false)), $true)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line.IndexOf($SearchTerm, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
        }
        return $false
    }
    finally { $reader.Dispose() }
}

if ($args.Count -gt 0) { Exit-WithError "unexpected argument(s): $($args -join ' ')" }

if ($Version) {
    if ($Path -or $Term) { Exit-WithError '-Version cannot be combined with a search' }
    Write-Output "simplesearch $ToolVersion"
    exit 0
}

if ([string]::IsNullOrEmpty($Path)) { Exit-WithError 'no search root given' }
if ([string]::IsNullOrEmpty($Term)) { Exit-WithError 'the search term is empty' }
if (-not (Test-Path -LiteralPath $Path -PathType Container)) { Exit-WithError "search root not found: $Path" }

try {
    $hitCount = 0
    # Placeholder walk; ticket #4 replaces it with the spec's own walker (no junctions, continue past errors).
    foreach ($file in (Get-ChildItem -LiteralPath $Path -Recurse -File -Force)) {
        if (Test-FileContainsTerm $file.FullName $Term) {
            Write-Output $file.FullName
            $hitCount++
        }
    }
}
catch {
    # Anything unexpected must not look like "no hit" (exit 1).
    Exit-WithError $_.Exception.Message
}

if ($hitCount -gt 0) { exit 0 }
exit 1
