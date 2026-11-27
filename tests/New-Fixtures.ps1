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

$wordStrictNs = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
# Content types of the other text-bearing parts (the same in Strict documents)
$wmlTypePrefix = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
$coreType = 'application/vnd.openxmlformats-package.core-properties+xml'

# Write a Word document from raw WordprocessingML: $Body is the inner XML of w:body (prefix w:), so runs,
# tabs and breaks are placed exactly. -PartName / -ContentType place and type the main document part;
# -Parts adds typed parts (part name -> @(content type, XML)); -Namespace is the main part's w: namespace;
# -ExtraEntries adds zip entries (name -> text), or replaces one of the above by name.
function Write-WordFixture([string]$Relative, [string]$Body, [string]$PartName = '/word/document.xml',
    [string]$ContentType = $docxMainType, $ExtraEntries = @{}, [string]$ContentTypesPartName = $PartName,
    $Parts = @{}, [string]$Namespace = $wordNs) {
    $overrides = "<Override PartName=""$ContentTypesPartName"" ContentType=""$ContentType""/>"
    foreach ($k in $Parts.Keys) { $overrides += "<Override PartName=""$k"" ContentType=""$($Parts[$k][0])""/>" }
    $entries = [ordered]@{}
    $entries['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    "$overrides</Types>"
    $entries['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""$($PartName.TrimStart('/'))""/></Relationships>"
    $entries[$PartName.TrimStart('/')] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    "<w:document xmlns:w=""$Namespace""><w:body>$Body<w:sectPr/></w:body></w:document>"
    foreach ($k in $Parts.Keys) { $entries[$k.TrimStart('/')] = $Parts[$k][1] }
    foreach ($k in $ExtraEntries.Keys) { $entries[$k] = $ExtraEntries[$k] }
    Write-ZipFixture $Relative $entries
}

# A WordprocessingML part (header, footer, footnotes, ...): root element w:$Root around $Inner.
function New-WordPart([string]$Root, [string]$Inner, [string]$Namespace = $wordNs) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "<w:$Root xmlns:w=""$Namespace"">$Inner</w:$Root>"
}

# A core properties part (docProps/core.xml) around $Inner (prefixes cp:, dc:, dcterms:).
function New-CoreProperties([string]$Inner) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' + $Inner + '</cp:coreProperties>'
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

# param-terms: search terms that are parameter names, or the end-of-parameters marker --
Write-Fixture 'param-terms/path.txt' "use -Path to name the search root`n"
Write-Fixture 'param-terms/include.txt' "use -Include to filter`n"
Write-Fixture 'param-terms/dashes.txt' "a -- b`n"

# repeat: the term on many lines of one file
Write-Fixture 'repeat/many.txt' (("needle`n" * 50) + "needle needle needle`n")

# progress: a search that runs well past the tool's 1 s progress delay (about 2.5 s under pwsh 7 in Docker), over
# far more files than throttled updates; one hit among them. Many short lines: slow to search, tiny when zipped.
$progressText = "x`n" * 50000
for ($i = 1; $i -le 200; $i++) { Write-Fixture ('progress/f{0:D3}.txt' -f $i) $progressText }
Write-Fixture 'progress/f050.txt' ($progressText + "the needle`n")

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

# word-parts: the term 'needle' only in one non-body part of each document; the body never holds it
$plainBody = New-Paragraph 'just the body'
Write-WordFixture 'word-parts/header.docx' $plainBody -Parts @{ '/word/header1.xml' = @(($wmlTypePrefix + 'header+xml'), (New-WordPart 'hdr' (New-Paragraph 'needle in the header'))) }
Write-WordFixture 'word-parts/footer.docx' $plainBody -Parts @{ '/word/footer1.xml' = @(($wmlTypePrefix + 'footer+xml'), (New-WordPart 'ftr' (New-Paragraph 'needle in the footer'))) }
Write-WordFixture 'word-parts/footnotes.docx' ('<w:p><w:r><w:t>body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>') -Parts @{
    '/word/footnotes.xml' = @(($wmlTypePrefix + 'footnotes+xml'), (New-WordPart 'footnotes' ('<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
                '<w:footnote w:id="1">' + (New-Paragraph 'needle in a footnote') + '</w:footnote>'))) }
Write-WordFixture 'word-parts/endnotes.docx' ('<w:p><w:r><w:t>body</w:t></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>') -Parts @{
    '/word/endnotes.xml' = @(($wmlTypePrefix + 'endnotes+xml'), (New-WordPart 'endnotes' ('<w:endnote w:id="1">' + (New-Paragraph 'needle in an endnote') + '</w:endnote>'))) }
Write-WordFixture 'word-parts/comments.docx' ('<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>body</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>') -Parts @{
    '/word/comments.xml' = @(($wmlTypePrefix + 'comments+xml'), (New-WordPart 'comments' ('<w:comment w:id="0" w:author="Reviewer" w:initials="R">' + (New-Paragraph 'needle in a comment') + '</w:comment>'))) }
# a text box anchored in the middle of its host paragraph, as Word writes it: DrawingML with a VML fallback, each
# holding the text box's paragraph. Host paragraph: 'host start and host end'; text box: 'boxed words'.
$textBoxContent = '<w:txbxContent>' + (New-Paragraph 'boxed words') + '</w:txbxContent>'
Write-WordFixture 'word-parts/textbox.docx' ('<w:p><w:r><w:t xml:space="preserve">host start </w:t></w:r><w:r>' +
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">' +
    '<w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="Text Box 1"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:txbx>' + $textBoxContent + '</wps:txbx></wps:wsp>' +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback>' +
    '<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>' + $textBoxContent + '</v:textbox></v:shape></w:pict>' +
    '</mc:Fallback></mc:AlternateContent></w:r><w:r><w:t>and host end</w:t></w:r></w:p>')
# field codes: a complex field (instruction in w:instrText) and a simple field (instruction in an attribute);
# only their displayed results are text
Write-WordFixture 'word-parts/field.docx' ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> HYPERLINK "http://example.com/" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>complex link text</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
    '<w:p><w:fldSimple w:instr=" HYPERLINK &quot;http://example.com/&quot; "><w:r><w:t>simple link text</w:t></w:r></w:fldSimple></w:p>')

# word-props: the term 'needle' only in one document property of each document; other properties and the
# body never hold it. Keywords also as language-tagged values (cp:value children, allowed by OPC), which must
# not join into one ('hay' + 'needle').
$otherProps = '<cp:lastModifiedBy>Someone Else</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">2026-11-27T10:00:00Z</dcterms:created>'
foreach ($prop in @(
        @{ File = 'title'; Xml = '<dc:title>A needle report</dc:title>' }
        @{ File = 'subject'; Xml = '<dc:subject>All about needles</dc:subject>' }
        @{ File = 'author'; Xml = '<dc:creator>Needle Person</dc:creator>' }
        @{ File = 'keywords'; Xml = '<cp:keywords>hay; needle; stack</cp:keywords>' }
        @{ File = 'keywords-lang'; Xml = '<cp:keywords xml:lang="en"><cp:value xml:lang="sv">hay</cp:value><cp:value>needle</cp:value></cp:keywords>' })) {
    Write-WordFixture "word-props/$($prop.File).docx" $plainBody -Parts @{ '/docProps/core.xml' = @($coreType, (New-CoreProperties ($prop.Xml + $otherProps))) }
}

# word-strict: a Strict-namespace document (body and header)
Write-WordFixture 'word-strict/strict.docx' (New-Paragraph 'strict body text') -Namespace $wordStrictNs -Parts @{
    '/word/header1.xml' = @(($wmlTypePrefix + 'header+xml'), (New-WordPart 'hdr' (New-Paragraph 'strict header text') $wordStrictNs)) }

# word-tracked: tracked changes. Each paragraph counts in two versions: as it is now (inserted text, no deleted
# text) and as it was before (deleted text, no inserted text); the two never mix.
# deleted: now 'the plan', before 'the hidden plan'
Write-WordFixture 'word-tracked/deleted.docx' ('<w:p><w:r><w:t xml:space="preserve">the </w:t></w:r>' +
    '<w:del w:id="1" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:delText xml:space="preserve">hidden </w:delText></w:r></w:del>' +
    '<w:r><w:t>plan</w:t></w:r></w:p>')
# inserted: now 'the added plan', before 'the plan'
Write-WordFixture 'word-tracked/inserted.docx' ('<w:p><w:r><w:t xml:space="preserve">the </w:t></w:r>' +
    '<w:ins w:id="1" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>' +
    '<w:r><w:t>plan</w:t></w:r></w:p>')
# replaced: a word replaced as Word writes it, deletion then insertion: now 'a dog house', before 'a cat house';
# the two joined ('catdog') is a phantom
Write-WordFixture 'word-tracked/replaced.docx' ('<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r>' +
    '<w:del w:id="1" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:delText>cat</w:delText></w:r></w:del>' +
    '<w:ins w:id="2" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:t>dog</w:t></w:r></w:ins>' +
    '<w:r><w:t xml:space="preserve"> house</w:t></w:r></w:p>')
# moved: a word moved within its paragraph (moved text is w:t on both sides): now 'alpha beta gamma',
# before 'beta alpha gamma'; both sides joined ('alpha beta alpha') is a phantom
Write-WordFixture 'word-tracked/moved.docx' ('<w:p>' +
    '<w:moveTo w:id="1" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:t xml:space="preserve">alpha </w:t></w:r></w:moveTo>' +
    '<w:r><w:t xml:space="preserve">beta </w:t></w:r>' +
    '<w:moveFrom w:id="2" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:t xml:space="preserve">alpha </w:t></w:r></w:moveFrom>' +
    '<w:r><w:t>gamma</w:t></w:r></w:p>')
# insdel: a word replaced ('red' -> 'blue'), then the new word deleted by another reviewer: now 'a  car', before
# 'a red car'. Inserted-then-deleted text is in neither version, so it cannot join the deleted word ('redblue').
Write-WordFixture 'word-tracked/insdel.docx' ('<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r>' +
    '<w:del w:id="1" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:r><w:delText>red</w:delText></w:r></w:del>' +
    '<w:ins w:id="2" w:author="Reviewer" w:date="2026-11-27T10:00:00Z"><w:del w:id="3" w:author="Other" w:date="2026-11-27T11:00:00Z">' +
    '<w:r><w:delText>blue</w:delText></w:r></w:del></w:ins><w:r><w:t xml:space="preserve"> car</w:t></w:r></w:p>')
# delfield: a deleted complex field: its displayed result counts, its code (w:delInstrText) does not
Write-WordFixture 'word-tracked/delfield.docx' ('<w:p><w:del w:id="1" w:author="Reviewer" w:date="2026-11-27T10:00:00Z">' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText xml:space="preserve"> HYPERLINK "http://example.com/" </w:delInstrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>old link text</w:delText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
    '</w:del></w:p>')
