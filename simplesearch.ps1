<#
.SYNOPSIS
    Lists every file under a directory that contains a piece of text.
.DESCRIPTION
    Searches the search root recursively and prints the full path of every hit (a file containing
    the search term within one line), one per line, on stdout. Letter case is ignored and the search
    term is taken literally. Word documents (.docx, .docm) are searched by their text, one paragraph being
    one line: body, headers, footers, footnotes, endnotes, comments and text boxes, plus the title, subject,
    author and keywords properties (one line each); field codes are not text. Under tracked changes, each
    paragraph is searched as it is now and as it was before the changes (with deleted text, without inserted
    text), never with deleted and inserted text mixed. Legacy .doc files and
    encrypted or damaged Word documents are skipped items. Hidden and system files are searched; Word's
    ~$ owner files are ignored.
    Every other file is a text file, searched line by line, unless it looks binary: a NUL byte in its first
    8 KB and no byte order mark (BOM). Binary files are skipped items, also when -Include names them.
    Text files are read as UTF-8, UTF-16 or UTF-32 when they start with a BOM; without one, as UTF-8 if they
    are valid UTF-8, else as Windows-1252. UTF-16 or UTF-32 without a BOM looks binary and is skipped.
    Composed and decomposed letters (a-ring as one character, or a + combining ring) are the same letter.
    Junctions and symbolic links to directories (and other directory links, such as DFS links and
    OneDrive folders) are not followed; they are skipped items.

    Anything that could not be searched is a skipped item, and the search carries on. After the search, one
    line on stderr counts the skipped items by reason, e.g.
        simplesearch: 3 items not searched (binary: 2; access denied: 1); add -ShowSkipped to list them
    With -ShowSkipped, each one is listed on stderr as well, before that line:
        skipped <file|directory> (<reason>): <full path>
    A search that takes longer than a second shows a progress bar with the number of files scanned so far;
    it is never written to stdout or stderr.
    The tool makes no network calls, writes no files and changes no settings.

    Exit codes: 0 = at least one hit, 1 = no hit, 2 = error.

    Usage:  simplesearch.ps1 [-Path] <search root> [-Term] <search term> [-Include <patterns>] [-ShowSkipped]
            simplesearch.ps1 -Version

    -Path     The search root: the directory to search, including all subdirectories. A local path or a
              UNC path (\\server\share\dir).
    -Term     The search term: literal text to look for. Letter case is ignored. A term that is exactly a
              parameter name: -Term:-Path in a PowerShell session; -- -Path from cmd.exe (powershell -File).
              Every argument after -- is a value.
    -Include  Search only files whose names match one of these wildcard patterns (* and ?), separated
              by commas. Letter case is ignored. Other files are neither searched nor reported.
              [...] is a character range: escape a literal [ with a backtick (`[).
    -ShowSkipped
              List every skipped item on stderr, not just their number.
    -Version  Print the tool version and exit.

    Requirements, installation, verifying the copy and known limits: see README.md beside this file.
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
    powershell -NoProfile -File C:\tools\simplesearch.ps1 C:\data "quick brown" -ShowSkipped > hits.txt 2> skipped.txt
    From cmd.exe: saves hits and skipped items to two files; %ERRORLEVEL% is the exit code.
.EXAMPLE
    .\simplesearch.ps1 -Version
    Prints the tool version.
#>
# No param() block: arguments are parsed by hand from $args (Read-Arguments), so that every bad command
# line exits 2. PowerShell's own binder fails before the script runs and exits 1, which reads as "no hit";
# and in a non-advanced script every declared parameter is positional, so a stray third argument
# (an unquoted two-word term) would silently become -Include. See docs/adr/0002.

$ErrorActionPreference = 'Stop'

$ToolVersion = '1.0.0'

# ZipArchive (.NET Framework 4.5+); Windows PowerShell 5.1 does not load it by itself.
Add-Type -AssemblyName System.IO.Compression

# Errors go to stderr as one plain line (no PowerShell error record formatting), then exit 2.
function Exit-WithError([string]$Message) {
    [Console]::Error.WriteLine("simplesearch: $Message")
    exit 2
}

# Skipped items, counted by reason for the summary line. The search carries on.
$script:skippedByReason = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([StringComparer]::Ordinal)
$script:skippedCount = 0
$script:showSkipped = $false

# Counts a skipped item; with -ShowSkipped also lists it on stderr: 'skipped <file|directory> (<reason>): <full path>'.
function Add-SkippedItem([string]$Kind, [string]$Reason, [string]$ItemPath) {
    $script:skippedCount++
    $n = 0
    [void]$script:skippedByReason.TryGetValue($Reason, [ref]$n)
    $script:skippedByReason[$Reason] = $n + 1
    if ($script:showSkipped) { [Console]::Error.WriteLine("skipped $Kind ($Reason): $ItemPath") }
}

# One line on stderr after the search, when anything was skipped: how many items, by reason (most first);
# without -ShowSkipped, how to list them.
function Write-SkippedSummary {
    if ($script:skippedCount -eq 0) { return }
    $groups = $script:skippedByReason.GetEnumerator() |
        Sort-Object @{ Expression = { $_.Value }; Descending = $true }, @{ Expression = { $_.Key }; Ascending = $true } |
        ForEach-Object { '{0}: {1}' -f $_.Key, $_.Value }
    $noun = 'items'
    if ($script:skippedCount -eq 1) { $noun = 'item' }
    $line = 'simplesearch: {0} {1} not searched ({2})' -f $script:skippedCount, $noun, ($groups -join '; ')
    if (-not $script:showSkipped) { $line += '; add -ShowSkipped to list them' }
    [Console]::Error.WriteLine($line)
}

# The .NET exception behind an error: method calls from PowerShell wrap it.
function Get-InnerException([System.Management.Automation.ErrorRecord]$ErrorRecord) {
    $e = $ErrorRecord.Exception
    while ($e -is [System.Management.Automation.MethodInvocationException] -and $e.InnerException) { $e = $e.InnerException }
    return $e
}

# Short reason for a skipped item, from the error that made it unreadable.
function Get-SkipReason([System.Management.Automation.ErrorRecord]$ErrorRecord, [string]$Kind, [string]$ItemPath) {
    $e = Get-InnerException $ErrorRecord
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

# Matching (inlined in the readers' loops: a function call per line costs ten times the search): the search
# term, NFC-normalised once at start-up, within one line, NFC-normalised so composed and decomposed letters
# (a-ring vs. a + combining ring) are the same; letter case ignored, culture-invariantly (OrdinalIgnoreCase).
# Normalize() throws on a lone surrogate, which neither the decoders (they replace it) nor XmlReader yield.

# A file opened for reading, shared read/write/delete: a file another program has open (e.g. a log being
# written, a document open in Word) can still be read.
function Open-SharedFile([string]$FilePath) {
    New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read,
        ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
}

# Byte order marks -> encoding, longest first: UTF-32LE (FF FE 00 00) must win over UTF-16LE (FF FE).
# The encodings have no preamble of their own (the reader starts after the BOM) and replace invalid input.
$ByteOrderMarks = @(
    @{ Bytes = [byte[]](0x00, 0x00, 0xFE, 0xFF); Encoding = (New-Object System.Text.UTF32Encoding($true, $false)) }
    @{ Bytes = [byte[]](0xFF, 0xFE, 0x00, 0x00); Encoding = (New-Object System.Text.UTF32Encoding($false, $false)) }
    @{ Bytes = [byte[]](0xEF, 0xBB, 0xBF); Encoding = (New-Object System.Text.UTF8Encoding($false)) }
    @{ Bytes = [byte[]](0xFE, 0xFF); Encoding = (New-Object System.Text.UnicodeEncoding($true, $false)) }
    @{ Bytes = [byte[]](0xFF, 0xFE); Encoding = (New-Object System.Text.UnicodeEncoding($false, $false)) }
)
# Without a BOM: strict UTF-8 (throws on invalid bytes), else Windows-1252 (decodes any byte).
$StrictUtf8 = New-Object System.Text.UTF8Encoding($false, $true)
$Windows1252 = [System.Text.Encoding]::GetEncoding(1252)

# The BOM entry the file starts with, or $null.
function Get-ByteOrderMark([byte[]]$Head, [int]$Count) {
    foreach ($bom in $ByteOrderMarks) {
        $b = $bom.Bytes
        if ($Count -lt $b.Length) { continue }
        $match = $true
        for ($i = 0; $i -lt $b.Length; $i++) { if ($Head[$i] -ne $b[$i]) { $match = $false; break } }
        if ($match) { return $bom }
    }
    return $null
}

# True when one line, decoded with $Encoding from byte $Offset on, holds the search term.
function Test-DecodedLinesContainTerm([System.IO.Stream]$Stream, [long]$Offset, [System.Text.Encoding]$Encoding, [string]$SearchTerm) {
    [void]$Stream.Seek($Offset, [System.IO.SeekOrigin]::Begin)
    # leaveOpen: the caller owns the stream (a failed strict UTF-8 pass is retried on it).
    $reader = New-Object System.IO.StreamReader($Stream, $Encoding, $false, 65536, $true)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            # Matching: see the note above Open-SharedFile.
            if ($line.Normalize().IndexOf($SearchTerm, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
        }
        return $false
    }
    finally { $reader.Dispose() }
}

# How much of a file's head is read to tell text from binary (git uses 8000 bytes).
$BinaryCheckLength = 8192

# Text reader. The head decides: a BOM -> text in that encoding (checked first: UTF-16/32 text holds NULs);
# else a NUL byte in the first 8 KB -> binary (skipped item, so UTF-16 without a BOM is binary too); else
# strict UTF-8, and when that fails, again from the start as Windows-1252. (A UTF-8 pass may return a hit
# before reaching the invalid byte that makes the file 1252; only text holding valid UTF-8 multi-byte
# sequences could make that a wrong hit, and Swedish 1252 text does not.)
function Test-TextFileContainsTerm([string]$FilePath, [string]$SearchTerm) {
    $stream = Open-SharedFile $FilePath
    try {
        $head = New-Object byte[] $BinaryCheckLength
        $count = 0
        while ($count -lt $head.Length) {
            $n = $stream.Read($head, $count, $head.Length - $count)
            if ($n -le 0) { break }
            $count += $n
        }
        $bom = Get-ByteOrderMark $head $count
        if ($bom) { return Test-DecodedLinesContainTerm $stream $bom.Bytes.Length $bom.Encoding $SearchTerm }
        if ([Array]::IndexOf($head, [byte]0, 0, $count) -ge 0) { throw (New-Object System.IO.InvalidDataException 'binary') }
        try { return Test-DecodedLinesContainTerm $stream 0 $StrictUtf8 $SearchTerm }
        catch {
            if (-not ((Get-InnerException $_) -is [System.Text.DecoderFallbackException])) { throw }
        }
        return Test-DecodedLinesContainTerm $stream 0 $Windows1252 $SearchTerm
    }
    finally { $stream.Dispose() }
}

# Word reader. Elements are matched by namespace + local name (DrawingML and Office Math have their own 't').
$WordNamespaces = @('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main')
$ContentTypesNamespace = 'http://schemas.openxmlformats.org/package/2006/content-types'
# Text-bearing parts, by content type (part names are only a convention; Strict documents use the same types).
$WordMainContentTypes = @(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
    'application/vnd.ms-word.document.macroEnabled.main+xml'
)
$WordTextContentTypes = $WordMainContentTypes + @(
    'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
    'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'
    'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'
    'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml'
    'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
)
# Core properties: title, subject, author and keywords are searched, one line each. Not the others (e.g.
# lastModifiedBy), nor app.xml (its Template 'Normal.dotm' would make 'normal' hit every document).
$CorePropertiesContentType = 'application/vnd.openxmlformats-package.core-properties+xml'
$CorePropertyElements = @(
    'http://purl.org/dc/elements/1.1/|title'
    'http://purl.org/dc/elements/1.1/|subject'
    'http://purl.org/dc/elements/1.1/|creator'
    'http://schemas.openxmlformats.org/package/2006/metadata/core-properties|keywords'
)
# A password-protected .docx is an OLE compound file holding the encrypted package, not a zip.
$OleSignature = 'D0-CF-11-E0-A1-B1-1A-E1'

function New-XmlReader([System.IO.Stream]$Stream) {
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $settings.IgnoreComments = $true
    $settings.IgnoreProcessingInstructions = $true
    [System.Xml.XmlReader]::Create($Stream, $settings)
}

# The parts of a Word package whose text is searched, in package order, as @{ Entry; IsCoreProperties }.
# Throws when there is no main document part. Part names are matched case-insensitively (OPC).
function Get-WordTextPart($Zip) {
    $defaults = New-Object System.Collections.Hashtable ([StringComparer]::OrdinalIgnoreCase)
    $overrides = New-Object System.Collections.Hashtable ([StringComparer]::OrdinalIgnoreCase)
    $typesEntry = $null
    foreach ($entry in $Zip.Entries) { if ($entry.FullName -eq '[Content_Types].xml') { $typesEntry = $entry } }
    if (-not $typesEntry) { throw (New-Object System.IO.InvalidDataException 'no [Content_Types].xml') }
    $stream = $typesEntry.Open()
    $reader = New-XmlReader $stream
    try {
        while ($reader.Read()) {
            if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element -or $reader.NamespaceURI -ne $ContentTypesNamespace) { continue }
            if ($reader.LocalName -eq 'Default') { $defaults[$reader.GetAttribute('Extension')] = $reader.GetAttribute('ContentType') }
            elseif ($reader.LocalName -eq 'Override') { $overrides[$reader.GetAttribute('PartName')] = $reader.GetAttribute('ContentType') }
        }
    }
    finally { $reader.Dispose(); $stream.Dispose() }
    $parts = New-Object System.Collections.Generic.List[object]
    $hasMain = $false
    foreach ($entry in $Zip.Entries) {
        $partName = '/' + $entry.FullName
        $type = $overrides[$partName]
        if (-not $type) { $type = $defaults[[System.IO.Path]::GetExtension($partName).TrimStart('.')] }
        if (-not $type) { continue }
        # Content types are case-insensitive (-contains and -eq ignore case).
        if ($WordMainContentTypes -contains $type) { $hasMain = $true }
        if ($WordTextContentTypes -contains $type) { $parts.Add(@{ Entry = $entry; IsCoreProperties = $false }) }
        elseif ($type -eq $CorePropertiesContentType) { $parts.Add(@{ Entry = $entry; IsCoreProperties = $true }) }
    }
    if (-not $hasMain) { throw (New-Object System.IO.InvalidDataException 'no document part') }
    return , $parts
}

# True when one of the searched core properties (see $CorePropertyElements) holds the search term. A value is
# all text inside the element: OPC lets keywords hold language-tagged cp:value children, kept apart by newlines.
function Test-CorePropertiesContainTerm($Entry, [string]$SearchTerm) {
    $stream = $Entry.Open()
    $reader = New-XmlReader $stream
    try {
        while ($reader.Read()) {
            if ($reader.NodeType -ne [System.Xml.XmlNodeType]::Element -or $reader.IsEmptyElement) { continue }
            if (-not ($CorePropertyElements -ccontains ($reader.NamespaceURI + '|' + $reader.LocalName))) { continue }
            $value = New-Object System.Text.StringBuilder
            $depth = $reader.Depth
            while ($reader.Read() -and $reader.Depth -gt $depth) {
                $type = $reader.NodeType
                # Each cp:value is a value of its own: a newline keeps neighbours from joining into one word.
                if ($type -eq [System.Xml.XmlNodeType]::Element) { [void]$value.Append("`n") }
                elseif ($type -eq [System.Xml.XmlNodeType]::Text -or $type -eq [System.Xml.XmlNodeType]::CDATA -or
                    $type -eq [System.Xml.XmlNodeType]::Whitespace -or $type -eq [System.Xml.XmlNodeType]::SignificantWhitespace) {
                    [void]$value.Append($reader.Value)
                }
            }
            # Matching: see the note above Open-SharedFile.
            if ($value.ToString().Normalize().IndexOf($SearchTerm, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
        }
        return $false
    }
    finally { $reader.Dispose(); $stream.Dispose() }
}

# True when one paragraph of the WordprocessingML part holds the search term. Paragraph buffers sit on a
# stack: a paragraph nested in a text box neither merges with nor hides its host paragraph. Runs are joined;
# tabs and manual line breaks stay inside the paragraph.
# Tracked changes: a paragraph is tested in two versions, now (without deleted text) and before (without inserted
# text), so deleted and inserted text never join into a phantom hit. Text both inserted and deleted (a reviewer's
# insertion deleted by another) is in neither. A buffer pair is @(now, before); 'before' is created at the
# paragraph's first tracked change, as a copy of 'now' so far, and stays $null in an unchanged paragraph (tested
# once). A deleted or inserted paragraph mark is not followed: each w:p stays one paragraph in both versions.
$DeletedRegions = @('del', 'moveFrom')
$InsertedRegions = @('ins', 'moveTo')
function Test-WordPartContainsTerm($Entry, [string]$SearchTerm) {
    $stream = $Entry.Open()
    $reader = New-XmlReader $stream
    $paragraphs = New-Object 'System.Collections.Generic.Stack[System.Text.StringBuilder[]]'
    $deletedDepth = 0
    $insertedDepth = 0
    try {
        [void]$reader.Read()
        while (-not $reader.EOF) {
            $inWordNamespace = $WordNamespaces -contains $reader.NamespaceURI
            if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element -and $inWordNamespace) {
                $name = $reader.LocalName
                # Properties hold no text, but w:pPr/w:tabs/w:tab defines tab stops.
                if ($name -eq 'pPr' -or $name -eq 'rPr') { $reader.Skip(); continue }
                if ($name -eq 'p') {
                    if (-not $reader.IsEmptyElement) { $paragraphs.Push([System.Text.StringBuilder[]]@((New-Object System.Text.StringBuilder), $null)) }
                }
                # Only regions count: an empty w:del/w:ins (e.g. a tracked table row mark in w:trPr) has no end tag.
                elseif ($DeletedRegions -ccontains $name) { if (-not $reader.IsEmptyElement) { $deletedDepth++ } }
                elseif ($InsertedRegions -ccontains $name) { if (-not $reader.IsEmptyElement) { $insertedDepth++ } }
                elseif ($paragraphs.Count -gt 0) {
                    $text = $null
                    $hasAdvanced = $false
                    if ($name -eq 't' -or $name -eq 'delText') { $text = $reader.ReadElementContentAsString(); $hasAdvanced = $true }
                    elseif ($name -eq 'tab' -or $name -eq 'ptab') { $text = "`t" }
                    elseif ($name -eq 'br' -or $name -eq 'cr') { $text = "`n" }
                    elseif ($name -eq 'noBreakHyphen') { $text = '-' }
                    if ($null -ne $text) {
                        $versions = $paragraphs.Peek()
                        $isDeleted = $deletedDepth -gt 0 -or $name -eq 'delText'
                        $isInserted = $insertedDepth -gt 0
                        if (($isDeleted -or $isInserted) -and $null -eq $versions[1]) {
                            $versions[1] = New-Object System.Text.StringBuilder($versions[0].ToString())
                        }
                        $now = $versions[0]
                        $before = $versions[1]
                        if (-not $isDeleted) { [void]$now.Append($text) }
                        if ($null -ne $before -and -not $isInserted) { [void]$before.Append($text) }
                    }
                    if ($hasAdvanced) { continue }
                }
            }
            elseif ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and $inWordNamespace) {
                $name = $reader.LocalName
                if ($name -eq 'p' -and $paragraphs.Count -gt 0) {
                    # Matching: see the note above Open-SharedFile.
                    foreach ($version in $paragraphs.Pop()) {
                        if ($null -ne $version -and $version.ToString().Normalize().IndexOf($SearchTerm, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
                    }
                }
                elseif ($DeletedRegions -ccontains $name -and $deletedDepth -gt 0) { $deletedDepth-- }
                elseif ($InsertedRegions -ccontains $name -and $insertedDepth -gt 0) { $insertedDepth-- }
            }
            [void]$reader.Read()
        }
        return $false
    }
    finally { $reader.Dispose(); $stream.Dispose() }
}

function Test-WordDocumentContainsTerm([string]$FilePath, [string]$SearchTerm) {
    $stream = Open-SharedFile $FilePath
    try {
        $head = New-Object byte[] 8
        $count = $stream.Read($head, 0, 8)
        if ($count -eq 8 -and [BitConverter]::ToString($head) -eq $OleSignature) {
            throw (New-Object System.IO.InvalidDataException 'encrypted, or in legacy .doc format')
        }
        [void]$stream.Seek(0, [System.IO.SeekOrigin]::Begin)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $true)
            try {
                foreach ($part in (Get-WordTextPart $zip)) {
                    if ($part.IsCoreProperties) { $isHit = Test-CorePropertiesContainTerm $part.Entry $SearchTerm }
                    else { $isHit = Test-WordPartContainsTerm $part.Entry $SearchTerm }
                    if ($isHit) { return $true }
                }
                return $false
            }
            finally { $zip.Dispose() }
        }
        catch {
            # Not a zip, a damaged entry, malformed XML or a DTD: one reason for all.
            $e = Get-InnerException $_
            if ($e -is [System.IO.InvalidDataException] -or $e -is [System.Xml.XmlException]) {
                throw (New-Object System.IO.InvalidDataException 'not a valid Word document')
            }
            throw
        }
    }
    finally { $stream.Dispose() }
}

# Classifier: picks the reader by file type. Throws (-> skipped item) for what cannot be searched.
function Test-FileContainsTerm([string]$FilePath, [string]$SearchTerm) {
    $extension = [System.IO.Path]::GetExtension($FilePath)
    if ($extension -eq '.docx' -or $extension -eq '.docm') { return Test-WordDocumentContainsTerm $FilePath $SearchTerm }
    if ($extension -eq '.doc') { throw (New-Object System.IO.InvalidDataException 'legacy .doc format, not supported') }
    return Test-TextFileContainsTerm $FilePath $SearchTerm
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
        catch { Add-SkippedItem 'directory' (Get-SkipReason $_ 'directory' $dirPath) $dirPath; continue }
        $subdirs = New-Object 'System.Collections.Generic.List[string]'
        foreach ($entry in $entries) {
            $entryPath = [System.IO.Path]::Combine($dirPath, $entry.Name)
            if ($entry -is [System.IO.DirectoryInfo]) {
                # Directory reparse points are never followed (no loops, nothing outside the search root), but
                # reported: .NET Framework cannot tell a junction or symbolic link from a DFS link or a OneDrive folder.
                if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { Add-SkippedItem 'directory' 'link, not followed' $entryPath }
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
# (in that order), -Include <patterns>, the switches -ShowSkipped and -Version; names in any letter case, also as -Name:value.
# Only these exact names are parameters; any other argument is a value (so a term may start with '-').
# An empty inline value (-Term: x) takes the next argument whatever it is; every argument after -- is a value,
# and a lone -- as the last argument is a value itself. Why both forms exist: docs/adr/0002.
$ParameterNames = @{ path = 'Path'; term = 'Term'; include = 'Include'; version = 'Version'; showskipped = 'ShowSkipped' }

# '-Name' or '-Name:value' for one of $ParameterNames (any letter case) -> @{ Name; HasInline; Inline }, else $null.
function Get-ParameterToken($Arg) {
    if (-not ($Arg -is [string]) -or $Arg -notmatch '^-([A-Za-z]+)(:(.*))?$') { return $null }
    $name = $ParameterNames[$Matches[1].ToLowerInvariant()]
    if (-not $name) { return $null }
    return @{ Name = $name; HasInline = [bool]$Matches[2]; Inline = $Matches[3] }
}

function Read-Arguments([object[]]$Arguments) {
    $parsed = @{ Path = $null; Term = $null; Include = $null; Version = $false; ShowSkipped = $false }
    $named = @{}
    $extra = @()
    $afterEndOfParameters = $false
    $i = 0
    while ($i -lt $Arguments.Count) {
        $arg = $Arguments[$i]
        $i++
        if ($afterEndOfParameters) { $extra += , $arg; continue }
        if ($arg -is [string] -and $arg -eq '--' -and $i -lt $Arguments.Count) { $afterEndOfParameters = $true; continue }
        $token = Get-ParameterToken $arg
        if (-not $token) { $extra += , $arg; continue }
        $name = $token.Name
        $hasInline = $token.HasInline
        $inline = $token.Inline
        if ($named.ContainsKey($name)) { Exit-WithError "-$name given more than once" }
        $named[$name] = $true
        if ($name -eq 'Version' -or $name -eq 'ShowSkipped') {
            if ($hasInline -and $inline) { Exit-WithError "-$name takes no value" }
            $parsed[$name] = $true
            continue
        }
        if ($hasInline -and $inline) { $value = $inline }
        elseif ($i -lt $Arguments.Count -and ($hasInline -or -not (Get-ParameterToken $Arguments[$i]))) {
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
$script:showSkipped = $cli.ShowSkipped

if ($Version) {
    if ($Path -or $Term -or $script:showSkipped) { Exit-WithError '-Version takes no other arguments' }
    Write-Output "simplesearch $ToolVersion"
    exit 0
}

if ([string]::IsNullOrEmpty($Path)) { Exit-WithError 'no search root given' }
if ([string]::IsNullOrEmpty($Term)) { Exit-WithError 'the search term is empty' }
# A term that cannot be normalised (a lone surrogate) is searched as given.
try { $Term = $Term.Normalize() } catch [ArgumentException] { }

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

# Progress: Write-Progress (drawn by the host, never on stdout or stderr), only once the search has run for
# $ProgressDelayMs (a quick search would just flash the bar), then at most every $ProgressIntervalMs: a
# Write-Progress call per file would cost more than the search on Windows PowerShell 5.1. The current file
# shows which one a long read is stuck on.
$ProgressDelayMs = 1000
$ProgressIntervalMs = 250
$progressActivity = "Searching $rootPath"

try {
    $script:hitCount = 0
    $script:scannedCount = 0
    $script:nextProgressMs = $ProgressDelayMs
    $progressClock = [System.Diagnostics.Stopwatch]::StartNew()
    Get-CandidateFile $rootPath $namePatterns | ForEach-Object {
        $file = $_
        if ($progressClock.ElapsedMilliseconds -ge $script:nextProgressMs) {
            Write-Progress -Activity $progressActivity -Status "Files scanned: $script:scannedCount" -CurrentOperation $file
            $script:nextProgressMs = $progressClock.ElapsedMilliseconds + $ProgressIntervalMs
        }
        $script:scannedCount++
        try { $isHit = Test-FileContainsTerm $file $Term }
        catch { Add-SkippedItem 'file' (Get-SkipReason $_ 'file' $file) $file; return }
        if ($isHit) {
            Write-Output $file
            $script:hitCount++
        }
    }
}
catch {
    # Anything unexpected must not look like "no hit" (exit 1); what was skipped so far is still counted.
    Write-SkippedSummary
    Exit-WithError $_.Exception.Message
}
finally { Write-Progress -Activity $progressActivity -Completed }

Write-SkippedSummary

if ($script:hitCount -gt 0) { exit 0 }
exit 1
