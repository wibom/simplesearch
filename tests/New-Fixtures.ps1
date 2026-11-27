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

Add-Type -AssemblyName System.IO.Compression

# Full path of a '/'-separated path relative to -Root; creates the parent directory.
function Get-FixturePath([string]$Relative) {
    $full = $Root
    foreach ($part in ($Relative -split '/')) { $full = Join-Path $full $part }
    $dir = Split-Path -Parent $full
    if (-not (Test-Path -LiteralPath $dir)) { [void][IO.Directory]::CreateDirectory($dir) }
    return $full
}

# Write a zip at a '/'-separated path relative to -Root; $Entries maps entry name -> UTF-8 text, in order.
function Write-ZipFixture([string]$Relative, $Entries) {
    $stream = [IO.File]::Create((Get-FixturePath $Relative))
    $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($name in $Entries.Keys) {
            $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), $utf8NoBom)
            try { $writer.Write($Entries[$name]) } finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose(); $stream.Dispose() }
}

$wordNs = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$docxMainType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
$docmMainType = 'application/vnd.ms-word.document.macroEnabled.main+xml'

# Write a Word document from raw WordprocessingML: $Body is the inner XML of w:body (prefix w:), so runs,
# tabs and breaks are placed exactly. -PartName / -ContentType place and type the main document part;
# -ExtraEntries adds zip entries (name -> text), or replaces one of the above by name.
function Write-WordFixture([string]$Relative, [string]$Body, [string]$PartName = '/word/document.xml',
    [string]$ContentType = $docxMainType, $ExtraEntries = @{}, [string]$ContentTypesPartName = $PartName) {
    $entries = [ordered]@{}
    $entries['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    "<Override PartName=""$ContentTypesPartName"" ContentType=""$ContentType""/></Types>"
    $entries['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""$($PartName.TrimStart('/'))""/></Relationships>"
    $entries[$PartName.TrimStart('/')] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    "<w:document xmlns:w=""$wordNs""><w:body>$Body<w:sectPr/></w:body></w:document>"
    foreach ($k in $ExtraEntries.Keys) { $entries[$k] = $ExtraEntries[$k] }
    Write-ZipFixture $Relative $entries
}

# One paragraph with one run per string (each run's text kept exactly, spaces included).
function New-Paragraph([string[]]$Runs) {
    $r = ($Runs | ForEach-Object { "<w:r><w:t xml:space=""preserve"">$_</w:t></w:r>" }) -join ''
    return "<w:p>$r</w:p>"
}

# Write a UTF-8 (no BOM) text file at a '/'-separated path relative to -Root.
function Write-Fixture([string]$Relative, [string]$Text) {
    [IO.File]::WriteAllText((Get-FixturePath $Relative), $Text, $utf8NoBom)
}

function Write-BytesFixture([string]$Relative, [byte[]]$Bytes) { [IO.File]::WriteAllBytes((Get-FixturePath $Relative), $Bytes) }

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

# encodings: the same Swedish line in every supported encoding. Lower-case words and upper-case letters,
# so a search in either case must find each file only when it is decoded right.
$swedish = 'r' + [char]0xE4 + 'ksm' + [char]0xF6 + 'rg' + [char]0xE5 + 's och ' + [char]0xC5 + [char]0xC4 + [char]0xD6
$swedishLine = "first line`n$swedish`nlast line`n"
function Write-EncodedFixture([string]$Relative, [string]$Text, [Text.Encoding]$Encoding, [byte[]]$Bom = @()) {
    Write-BytesFixture $Relative ([byte[]]$Bom + $Encoding.GetBytes($Text))
}
Write-EncodedFixture 'encodings/cp1252.txt' $swedishLine ([Text.Encoding]::GetEncoding(1252))
# the first byte that is not valid UTF-8 comes after 85 KB of ASCII, past the reader's 64 KB buffer: lines are
# read as UTF-8 first, and the file must still be searched again from the start as Windows-1252
Write-EncodedFixture 'encodings/cp1252-late.txt' (("plain ascii line`n" * 5000) + $swedishLine) ([Text.Encoding]::GetEncoding(1252))
Write-EncodedFixture 'encodings/utf8.txt' $swedishLine $utf8NoBom
Write-EncodedFixture 'encodings/utf8-bom.txt' $swedishLine $utf8NoBom @(0xEF, 0xBB, 0xBF)
Write-EncodedFixture 'encodings/utf16le.txt' $swedishLine (New-Object Text.UnicodeEncoding($false, $false)) @(0xFF, 0xFE)
Write-EncodedFixture 'encodings/utf16be.txt' $swedishLine (New-Object Text.UnicodeEncoding($true, $false)) @(0xFE, 0xFF)
Write-EncodedFixture 'encodings/utf32le.txt' $swedishLine (New-Object Text.UTF32Encoding($false, $false)) @(0xFF, 0xFE, 0x00, 0x00)
Write-EncodedFixture 'encodings/utf32be.txt' $swedishLine (New-Object Text.UTF32Encoding($true, $false)) @(0x00, 0x00, 0xFE, 0xFF)
Write-Fixture 'encodings/other.txt' "nothing Swedish here`n"
# an empty file, a BOM alone, and a file shorter than the UTF-32LE BOM it starts like: searched, no hit
Write-BytesFixture 'encodings/empty.txt' @()
Write-BytesFixture 'encodings/bom-only.txt' @(0xEF, 0xBB, 0xBF)
Write-BytesFixture 'encodings/short.txt' @(0xFF, 0xFE, 0x00)

# binary: a NUL byte in the first 8 KB (8192 bytes) without a BOM makes a file binary, whatever its name;
# each file also holds the term in plain bytes. The last NUL that counts is at offset 8191; one at 8192 does not.
$ascii = [Text.Encoding]::ASCII
Write-Fixture 'binary/ok.txt' "needle`n"
Write-BytesFixture 'binary/blob.bin' ([byte[]](0x7F, 0x45, 0x4C, 0x46, 0x02, 0x01, 0x00, 0x00) + $ascii.GetBytes("needle`n"))
Write-BytesFixture 'binary/nul-at-8191.txt' ($ascii.GetBytes("needle`n" + ('x' * (8191 - 7))) + [byte[]](0x00) + $ascii.GetBytes("`n"))
Write-BytesFixture 'binary/nul-at-8192.txt' ($ascii.GetBytes("needle`n" + ('x' * (8192 - 7))) + [byte[]](0x00) + $ascii.GetBytes("`n"))
# UTF-16 without a BOM: its NULs make it binary (documented limit)
Write-BytesFixture 'binary/utf16-no-bom.txt' ([Text.Encoding]::Unicode.GetBytes("needle`n"))

# lines: 'cross' + 'over' on two lines, with every line ending (LF, CRLF, CR), also in UTF-16; 'one line' is a hit
Write-Fixture 'lines/lf.txt' "the line ends with cross`nover starts the next`n"
Write-Fixture 'lines/crlf.txt' "the line ends with cross`r`nover starts the next`r`n"
Write-Fixture 'lines/cr.txt' "the line ends with cross`rover starts the next`r"
Write-EncodedFixture 'lines/utf16.txt' "the line ends with cross`r`nover starts the next`r`n" (New-Object Text.UnicodeEncoding($false, $false)) @(0xFF, 0xFE)
Write-Fixture 'lines/one.txt' "crossover on one line`n"

# surrogate: UTF-16 text holding a lone surrogate (invalid, but seen in the wild) is still searched
Write-BytesFixture 'surrogate/lone.txt' ([byte[]](0xFF, 0xFE, 0x00, 0xD8) + [Text.Encoding]::Unicode.GetBytes(" needle`n"))

# nfd: composed (NFC) and decomposed (NFD, as macOS may save it) text; a search in one form finds the other
$ring = [string][char]0x030A
$diaeresis = [string][char]0x0308
Write-Fixture 'nfd/decomposed.txt' ('en sm' + 'o' + $diaeresis + 'rga' + $ring + 's' + "`n")
Write-Fixture 'nfd/composed.txt' ('k' + [char]0xE5 + 'ldolmar' + "`n")

# word: Word documents built from raw WordprocessingML (exact control over runs)
Write-WordFixture 'word/body.docx' ((New-Paragraph 'first paragraph') + (New-Paragraph 'some body text here'))
Write-WordFixture 'word/macro.docm' (New-Paragraph 'macro body text') -ContentType $docmMainType
# a term split across runs (with run properties between, as after a partial edit)
Write-WordFixture 'word/split.docx' ('<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>sp</w:t></w:r>' +
    '<w:r><w:rPr><w:b/></w:rPr><w:t>li</w:t></w:r><w:r><w:t xml:space="preserve">t te</w:t></w:r><w:r><w:t>rm</w:t></w:r></w:p>')
# a term spanning two paragraphs ('cross' + 'over')
Write-WordFixture 'word/span.docx' ((New-Paragraph 'the paragraph ends with cross') + (New-Paragraph 'over starts the next'))
# tab and manual line break: within the paragraph, and never joining the words either side; the tab stop in
# the paragraph properties is not text
Write-WordFixture 'word/tabs.docx' ('<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>' +
    '<w:r><w:t>tab</w:t><w:tab/><w:t>stop</w:t><w:t xml:space="preserve"> and break</w:t><w:br/><w:t>dance</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>carriage</w:t><w:cr/><w:t>return; e</w:t><w:noBreakHyphen/><w:t>mail</w:t></w:r></w:p>')
# the main part is found by content type, whatever its name and name case; word/document.xml here is only a decoy
Write-WordFixture 'word/odd.docx' (New-Paragraph 'oddly placed body') -PartName '/word/Main.XML' -ContentTypesPartName '/WORD/main.xml' `
    -ExtraEntries @{ 'word/document.xml' = "<w:document xmlns:w=""$wordNs""><w:body>$(New-Paragraph 'decoy body')</w:body></w:document>" }

# nfd: a decomposed paragraph in a Word document
Write-WordFixture 'nfd/decomposed.docx' (New-Paragraph ('ett sm' + 'o' + $diaeresis + 'rga' + $ring + 'sbord'))

# word-bad: Word documents that cannot be searched (each holds the term in plain bytes), beside one that can
$oleHead = [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1) + (New-Object byte[] 504)
Write-WordFixture 'word-bad/ok.docx' (New-Paragraph 'needle')
# legacy binary .doc and a password-encrypted .docx: both OLE compound files (the latter holds an EncryptedPackage stream)
Write-BytesFixture 'word-bad/old.doc' ($oleHead + [Text.Encoding]::ASCII.GetBytes('WordDocument needle'))
Write-BytesFixture 'word-bad/encrypted.docx' ($oleHead + [Text.Encoding]::Unicode.GetBytes('EncryptedPackage') + [Text.Encoding]::ASCII.GetBytes('needle'))
# not a zip; a zip that is no Word package; malformed XML; a DTD (prohibited)
Write-Fixture 'word-bad/corrupt.docx' "needle, but not a zip`n"
Write-ZipFixture 'word-bad/notword.docx' @{ 'notes.txt' = 'needle' }
# (the break comes before the term: a document is read only up to the first line holding the search term)
Write-WordFixture 'word-bad/malformed.docx' ('<w:p><w:r><w:t>broken</w:r></w:p>' + (New-Paragraph 'needle'))
Write-WordFixture 'word-bad/dtd.docx' (New-Paragraph 'needle') -ExtraEntries @{ 'word/document.xml' = '<?xml version="1.0"?><!DOCTYPE d [<!ENTITY e "needle">]>' +
    "<w:document xmlns:w=""$wordNs""><w:body><w:p><w:r><w:t>&e;</w:t></w:r></w:p></w:body></w:document>" }
