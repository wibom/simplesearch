# Prior art, techniques and future formats

Research for `simplesearch.ps1`. Researched 2026-11-27. PDF section researched 2026-11-28. Uses GLOSSARY terms (search root, search term, line, hit, text file, Word document, skipped file).
Every claim links to its primary source. **[unverified]** means no primary source confirmed it.

## Summary

- **Build it ourselves. Don't adopt an existing tool.** None of the candidates meets all the constraints: Windows PowerShell 5.1, no dependencies, a single file, an airgapped machine, and searching inside Word documents. `findstr` and `Select-String` can't read Word documents. Word COM needs Office installed. Windows Search depends on an indexer. The PowerShell modules need installing. Ideas worth borrowing: `Select-String -List` (stop at the first hit per file), ripgrep's order of checking the BOM before the NUL test, and git's 8000-byte NUL test.
- **Walk the directories ourselves; don't rely on `Get-ChildItem -Recurse`.** Use an explicit stack, enumerate one directory at a time (`DirectoryInfo.EnumerateFileSystemInfos()`) inside a try/catch, and never descend into directories marked `ReparsePoint`. Why:
  - 5.1 has no `-FollowSymlink` and is reported to follow links during recursion.
  - .NET Framework `AllDirectories` follows reparse points, and one access-denied error ends the whole enumeration.
  - The walk then behaves the same on 5.1 and pwsh 7.
  - Report directories we can't read and paths that are too long, rather than letting them disappear silently.
- **Text files:** check for a BOM **before** the NUL test, because UTF-16 and UTF-32 text contains NUL bytes. Order:
  1. BOM: UTF-32LE `FF FE 00 00` must be tested before UTF-16LE `FF FE`.
  2. No BOM, NUL byte in the first 8 KB → binary → skipped file.
  3. Strict UTF-8 via `UTF8Encoding($false,$true)`, which throws on invalid bytes.
  4. Fallback: `Encoding.GetEncoding(1252)`.
- **The pwsh 7 test loop is easier than ADR-0001 assumes:** pwsh registers `CodePagesEncodingProvider` itself at engine start-up, so `GetEncoding(1252)` works in the Docker loop with no extra code.
- **Matching:** use `IndexOf(term, [StringComparison]::OrdinalIgnoreCase)`.
  - It handles å/ä/ö casing.
  - It doesn't depend on culture, and it gives the same result on .NET Framework (NLS) and pwsh 7 (ICU). Culture-aware `IndexOf` does not: it differs between those runtimes, which would make the Docker loop unreliable.
  - Optionally apply NFC normalization to both the search term and the text, so a decomposed å still matches.
- **Word documents:**
  - Open with `ZipArchive` (`Add-Type -AssemblyName System.IO.Compression`).
  - Pick text parts by **content type** from `[Content_Types].xml`, not by file-name pattern: main document (including the macro-enabled variant), header, footer, footnotes, endnotes, comments.
  - Look part names up case-insensitively, as the packaging standard (OPC) requires.
  - Stream each part with `XmlReader` (DTDs prohibited). Keep a **stack** of paragraph buffers: every `w:p` start pushes a new buffer, the end pops it and tests it. This handles nested paragraphs in text boxes and joins text that Word split across runs.
  - Match elements by local name **plus** the WordprocessingML namespace, either Transitional or Strict. `t` also exists in the DrawingML and math namespaces.
- **Text that counts:**
  - Count `w:t`. `w:tab`, `w:ptab` → `\t`. `w:br`, `w:cr` → `\n`, with no line split. `w:noBreakHyphen` → `-`. Drop `w:softHyphen`.
  - **Exclude** `w:instrText`: it holds field codes, not visible text.
  - **`w:delText` (tracked deletions) needs a decision from you.** This research recommends counting it in a second "original" view of each paragraph (see Open questions).
  - Duplicate text from `mc:AlternateContent` is harmless when the only question is whether the file is a hit.
- **Skipped files:**
  - A Word document that isn't a valid zip → skipped. This includes password-encrypted ones, which are OLE compound files.
  - Legacy `.doc` → skipped.
  - A path that's too long or access denied → skipped. 5.1 does not read a path over 260 characters with `LongPathsEnabled=0` (the tested server); a `\\?\` prefix does (see [Windows 5.1 findings](#windows-51-findings-manual-loop)).
- **SPSS `.sav` / `.zsav` (future):** feasible in pure 5.1.
  - Cheap first step: read only the dictionary metadata (variable names, labels, value labels, document lines), which is stored uncompressed and well documented by PSPP.
  - Full string data: add the bytecode decoder plus `DeflateStream` after skipping the 2-byte zlib header. Moderate effort, low–medium risk.
- **SAS `.sas7bdat` (future):** the format is reverse-engineered.
  - Column names and labels: moderate effort.
  - Full data with RLE/RDC decompression: high effort and risk.
  - Value labels aren't stored in the file at all; they live in format catalogs.
- **Naive "strings"-style byte scan:**
  - Good enough as a first step for uncompressed `.sav` and `.sas7bdat` files, and for `.sav` metadata.
  - Misses: data in ZSAV files (zero recall), RDC-compressed SAS files, and terms that cross an 8-byte chunk in bytecode-compressed `.sav` files.
- **SPSS syntax `.sps` and SAS programs `.sas` are text files**, so the text-file path already covers them.
- **PDF (future): build a minimal extractor ourselves; no tool or library fits.**
  - pdftotext, pdfgrep, ripgrep-all and MuPDF need installing (GPL/AGPL). PdfPig (Apache-2.0) is ~5.7 MB of DLLs, about 38× the paste budget. `Windows.Data.Pdf` only renders pages to images.
  - The format is fully specified (ISO 32000-1). Needed: object scan including object streams, Flate via `DeflateStream`, font decoding (ToUnicode, WinAnsi = 1252, MacRoman, Differences) and `Tj`/`TJ` text with lines grouped by baseline. High effort, medium risk.
  - Measure the server's PDFs first (counts-only probe): the share of Identity-H, encrypted and scanned files decides the scope.
- **PDF naive byte scan is almost useless:** content streams are Flate-compressed. Even inflated, bytes are font-specific (MacRoman `ä` = `0x8A`; Identity-H = glyph ids) and spaces are often implicit. Scanned (image-only) PDFs have no text → skipped item; OCR is out of scope.

## Q1 — Prior art and techniques

### Existing tools

| Candidate | Meets constraints? | Verdict |
|---|---|---|
| `findstr /s /i /m /l /c:"term"` | Built in. `/m` prints only the file name, `/p` skips files with non-printable characters ([findstr]). The docs say nothing about Unicode or UTF-8 support **[unverified]**. Can't look inside Word documents, whose parts are zip-compressed. | **Reject.** Borrow the idea of a "file names only" mode. |
| `Select-String -SimpleMatch -List` | Built into 5.1. `-List` stops at the first match per file ([sls51]). Detects a BOM, otherwise assumes UTF-8 — but the same page gives the `-Encoding` default as `Default` (ANSI), so the doc contradicts itself. Matching "uses the current culture" ([sls51]). No binary detection; no Word documents. | **Reject as the search engine.** Its encoding fallback can't be customized and its culture-dependent matching differs between 5.1 and 7. Borrow the `-List` short-circuit. |
| Windows Search / IFilter | IFilters extract text so Windows Search can index it ([ifilter]); queries go against the index ([wsearch-sql]). Results depend on the index service and its scope. Calling an IFilter directly needs COM/P-Invoke. Whether the indexer is present on Windows Server, and whether a docx IFilter ships with Windows, is **[unverified]**. | **Reject.** Not deterministic and not available everywhere. |
| Word COM (`New-Object -ComObject Word.Application`) | Microsoft's own Scripting Guy example ([sg-word]). Needs Office installed and is slow. | **Reject** (dependency). |
| Gist: `Expand-Archive` + `[xml]` on `word/document.xml` ([gist]) | Plain PowerShell, but extracts to temp files and only reads the body. | **Borrow** the joining of `w:p`/`w:t`; **reject** temp-file extraction and body-only reading. |
| PowerShellWeb `OpenXML` module ([psweb-oxml]) | Installed with `Install-Module`, so not airgap-friendly or single-file. | **Reject.** |
| ripgrep | External binary. Useful design reference: a file is binary iff it contains NUL; BOM sniffing transcodes UTF-16 before searching ([rg-guide]). | **Borrow** the order: BOM first, then the NUL test. |
| git | Binary iff there is a NUL in the first 8000 bytes (`FIRST_FEW_BYTES 8000`, [git-xdiff]). | **Borrow.** Our 8 KB rule matches. |

### Opening Word documents (.docx/.docm)

- **Assemblies:**
  - `ZipArchive` is in `System.IO.Compression.dll` and exists from .NET Framework 4.5 ([ziparchive]).
  - `ZipFile` / `ZipFile.OpenRead` is in `System.IO.Compression.FileSystem.dll` ([zipfile]).
  - Recommendation: `Add-Type -AssemblyName System.IO.Compression`, then `New-Object IO.Compression.ZipArchive($fileStream, 'Read')`. That avoids the second assembly. Whether 5.1 already loads these assemblies is **[unverified]**, so always call `Add-Type`.
  - The constructor throws `InvalidDataException` when "the contents of the stream are not in the zip archive format" ([zactor]) → skipped file.
- **Alternative:** `System.IO.Packaging.Package` (WindowsBase.dll, [package]) understands OPC natively, and pwsh 7 ships it ([pwsh-sdk]). It isn't needed, and how strictly it rejects files from other tools is **[unverified]**.
- **Encrypted documents:** a password-protected docx is an OLE compound file containing an `EncryptedPackage` stream, not a zip ([offcrypto]) → skipped file.
- **Finding the parts:**
  - The content-type list (the "Media Types stream") is stored as the ZIP item `[Content_Types].xml` ([ecma376] Part 2 §7.2.3). Each part's content type comes from an `Override` element (by part name) or a `Default` element (by extension).
  - Part names are compared case-insensitively for ASCII ([ecma376] Part 2 §6.2.2.3). So don't rely on case-sensitive entry lookup; build a case-insensitive map from `Entries`. Whether `GetEntry` is case-sensitive isn't documented **[unverified]**.
  - Content types to accept ([ecma376] Part 1 §11.3; [offmacro2] for .docm):
    - `application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml` (plus `…template.main+xml`)
    - `application/vnd.ms-word.document.macroEnabled.main+xml` (.docm)
    - `…wordprocessingml.header+xml`, `…footer+xml`, `…footnotes+xml`, `…endnotes+xml`, `…comments+xml`
  - Why content types rather than file-name globs: OPC lets part names be arbitrary; Word's `word/document.xml`, `word/header1.xml` and so on are a convention. Content types take one small XML read, whereas following relationships means walking `_rels/.rels` and `word/_rels/document.xml.rels`.
  - Rare: OPC allows "interleaved" pieces (`name/[0].piece`, [ecma376] Part 2). Treat a document using them as a skipped file.
  - Out of scope unless you decide otherwise:
    - Glossary document: building blocks "not visible within the contents of the main document" ([ecma376] Part 1 §11.3.8).
    - altChunk imported content (HTML/RTF/text parts, [ecma376] Part 1 §11.3.1).
    - SmartArt and chart text (`a:t` in DrawingML parts).
- **Namespaces:**
  - Transitional (what Word writes by default): `http://schemas.openxmlformats.org/wordprocessingml/2006/main` ([oxml-structure]).
  - Strict: `http://purl.oclc.org/ooxml/wordprocessingml/main` ([ecma376] Part 1 §11.3.10).
  - Accept both. Never match `t` by local name alone, because DrawingML and Office Math also have `t` elements.
- **Paragraphs and text:**
  - Paragraph = `w:p` ([ecma376] Part 1 §17.3.1.22); text = `w:t` (§17.3.3.31).
  - Text boxes: `w:txbxContent` holds full WordprocessingML (paragraphs) inside a drawing that sits inside a run of the outer paragraph. A `txbxContent` nested inside another is non-conformant ([ecma376] Part 1 §20.4.2.38). The push/pop stack keeps the text-box paragraph separate from its host paragraph.
  - `mc:AlternateContent` has `Choice` and `Fallback` children ([altcontent]). Text boxes usually show up in both (DrawingML plus VML fallback) **[unverified for every Word version]**, so their text appears twice. Harmless for deciding whether a file is a hit.
  - Moved text (tracked moves) appears twice as `w:t`, in `moveFrom` and `moveTo` ([ecma376] Part 1 §17.13.5.22). Harmless.
  - `w:delText` marks text inside a deleted region (`w:del`) ([ecma376] Part 1 §17.3.3.7). Mixing it into the same string as the current text can produce phantom matches such as "catdog". If deleted text should count, build two strings per paragraph: *current* (`w:t` only) and *original* (`w:delText` plus `w:t` outside `w:ins`), and test both.
  - `w:instrText` holds field codes inside a complex field ([ecma376] Part 1 §17.16.23), for example `HYPERLINK "url"` or `MERGEFIELD`. Not visible; recommend excluding it. The visible result of a field is ordinary `w:t`. Edge case: `instrText` outside a complex field "should be treated as regular text" (same section). Ignore it.
  - `w:tab`, `w:br`, `w:cr`, `w:noBreakHyphen`, `w:softHyphen` are run content ([ecma376] Part 1 §17.3.3.32, .1, .4, .18, .29). Mapping (our own choice, not from the spec): tab → `\t`, br/cr → `\n` inside the line (Word's own Find treats a manual line break as its own character **[unverified]**), non-breaking hyphen → `-`, soft hyphen → nothing.
- **XML safety:** `XmlReaderSettings.DtdProcessing = Prohibit` throws `XmlException` when a DTD is present ([dtd]) → skipped file.

### Encoding detection

- **BOMs** ([unicode-bom]):
  - `00 00 FE FF` UTF-32BE
  - `FF FE 00 00` UTF-32LE
  - `FE FF` UTF-16BE
  - `FF FE` UTF-16LE
  - `EF BB BF` UTF-8
  - Test UTF-32LE before UTF-16LE (same first two bytes). UTF-16 text without a BOM will be classed as binary — an accepted limitation.
- **Strict UTF-8:** `New-Object Text.UTF8Encoding($false, $true)`. The second argument means "throw an exception when an invalid encoding is detected" ([utf8ctor]). `GetString` then throws `DecoderFallbackException` (a subclass of `ArgumentException`) ([utf8getstring]).
  - Decode the **whole** byte array, or use one `Decoder` across chunks. Decoding chunks independently breaks multi-byte characters at chunk edges.
  - Pure ASCII passes as UTF-8, which is correct.
- **Windows-1252:**
  - .NET Framework: `GetEncoding` "relies on the underlying platform to support most code pages" ([getencoding]), and 1252 is available.
  - .NET Core/5+: only ASCII, Latin-1, UTF-7, UTF-8, UTF-16 and UTF-32 are built in; other code pages need `Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)` ([codepages]).
  - **pwsh 7 already does this** in the static constructor of `AutomationEngine` ([pwsh-engine]), so no extra package or code is needed in the Docker loop. Calling `RegisterProvider` again is harmless ([codepages]), so the script may guard with it anyway.
  - 1252 decodes every byte, so it can never fail as a last resort. How .NET maps the 5 bytes undefined in 1252 (0x81, 0x8D, 0x8F, 0x90, 0x9D) is **[unverified]**.

### Case-insensitive literal matching (å/ä/ö)

- `OrdinalIgnoreCase` compares char by char with case removed: `á`/`Á` are equal, `a`/`á` are not ([bp-strings]). That is exactly right for å/Å, ä/Ä, ö/Ö. Microsoft recommends Ordinal/OrdinalIgnoreCase as the "safe default for culture-agnostic string matching" ([bp-strings]).
- Culture-aware `IndexOf` (CurrentCulture/InvariantCulture IgnoreCase):
  - The result depends on the thread culture ([bp-strings]).
  - It differs between NLS (.NET Framework, so 5.1) and ICU (.NET 5+, so pwsh 7). Under ICU, zero-weight characters such as `\0` are not found ([icu]).
  - A Docker test passing under ICU would therefore not prove 5.1 behaviour.
  - Benefit: it matches canonically equivalent forms, e.g. precomposed and decomposed å **[unverified for NLS]**.
- **Recommendation:** `OrdinalIgnoreCase`. Optionally `String.Normalize()` (NFC by default, available since .NET Framework 2.0, [normalize]) on both the search term and each line, so decomposed input (rare; seen e.g. in files from macOS) still matches.

### Directory traversal on 5.1

- `Get-ChildItem` in 5.1:
  - Without `-Force`, hidden items aren't returned; `-Force` gets "hidden or system files" ([gci51]).
  - `-Attributes` can exclude `ReparsePoint` ([gci51]).
  - The 5.1 syntax has no `-FollowSymlink`. The 5.1 doc page does describe it, but labels it "introduced in PowerShell 6.0" ([gci51]).
  - In pwsh 7, symlinks to directories are "displayed … but [it] doesn't recurse into them" ([gci74]). The source code skips name-surrogate reparse points (symlinks and junctions) unless `-FollowSymlink` is given ([pwsh-fsp]).
  - That Windows PowerShell 5.1 *does* follow them comes only from a community issue ([ps-9126]) **[unverified, closed source]**.
- `[IO.Directory]::EnumerateFiles(..., AllDirectories)` on .NET Framework:
  - Reference source pushes every "normal directory" onto the stack. The reparse-point exclusion sits inside `#if EXCLUDE_REPARSEPOINTS`, i.e. it is compiled out ([refsrc-enum]), so junctions **are followed** and loops are possible.
  - Any Win32 error other than not-found calls `HandleError` → `Dispose()` and throws ([refsrc-enum]). One `UnauthorizedAccessException` **ends the whole enumeration**.
  - `EnumerationOptions` (`IgnoreInaccessible`) exists only on .NET Core 2.1+ ([enumfiles]).
- **Long paths:**
  - Windows 10 1607+ lifts `MAX_PATH` only when the `LongPathsEnabled` registry value is set **and** the app manifest declares `longPathAware` ([maxpath]).
  - .NET Framework supports long paths for apps *targeting* 4.6.2. Apps targeting older versions must opt in via `Switch.System.IO.BlockLongPaths=false` in app.config ([netfx-whatsnew]).
  - The `\\?\` prefix allows 32,767 characters at the Win32 level ([maxpath]).
  - Whether `powershell.exe` opts in through its manifest or config is still **[unverified]**: the tested server has `LongPathsEnabled=0`, which blocks plain long paths for every process. A `\\?\`-prefixed path works there (see [Windows 5.1 findings](#windows-51-findings-manual-loop)).
- **Recommended walker:**
  - Stack of `DirectoryInfo`. For each, `try { foreach ($i in $dir.EnumerateFileSystemInfos()) … } catch { record skipped directory }`.
  - Push subdirectories unless `Attributes -band ReparsePoint`.
  - Hidden and system items are included, because the .NET enumeration doesn't filter them.
  - Same behaviour on 5.1 and pwsh 7, no cmdlet differences, and every error is visible.

### Windows 5.1 findings (manual loop)

Observed with the self-test bundle on Windows Server 2019 (Windows PowerShell 5.1, sv-SE), rounds of 2026-11-27 (#4 onwards; v1.0.0 round 99/99 pass).

- **Long paths: 5.1 does not read them plainly on the tested server** (`LongPathsEnabled=0`). A file with a ~300-character path, listed fine by the walker (each directory under 248 characters), cannot be opened. .NET raises **no** `PathTooLongException`: the open fails with "not found" (`FileNotFoundException` / `DirectoryNotFoundException`), because Win32 rejects the over-long path. With `LongPathsEnabled=0` that is the machine's doing; whether `powershell.exe` would read them with `LongPathsEnabled=1` (manifest opt-in) stays untested, as no server at hand has it set. The tool reports a not-found error on a path at or over 260 characters (248 for a directory) as `path too long`; the long-path case checks that reason. Creating the fixture needs robocopy, which handles long paths itself.
- **The `\\?\` prefix works on 5.1.** The v1.0.0 bundle's `long path probe:` note (CLR 4.0.30319.42000, i.e. .NET Framework 4.8): `LongPathsEnabled=0; 300-char path: plain read failed [DirectoryNotFoundException], \\?\ read ok`. So the tool could read long paths by prefixing local (`\\?\C:\...`) and UNC (`\\?\UNC\server\share\...`) paths; v1 does not, and documents the limit instead (the file is reported, not lost).
- **Junctions are not followed.** The walker skips every directory with the `ReparsePoint` attribute, so a junction looping back to its own root and one pointing out of the root are both reported as skipped items (`link, not followed`); the search ends normally (no 120 s timeout) and finds the real file. Directory symbolic links behave the same (the links case passed on 5.1 in the v1.0.0 round). Whether 5.1's own `Get-ChildItem -Recurse` follows junctions (above, [ps-9126]) was not tested: the custom walker makes it moot.

## Q2 — Future formats

### SPSS `.sav` / `.zsav`

Source: PSPP developer guide. gnu.org was unreachable at research time, so the pages were read from the 2025 Wayback snapshot of the same URLs.

- **Layout:**
  - Header record: `rec_type` is `$FL2` (uncompressed or bytecode) or `$FL3` (zlib); `compression` is 0, 1 or 2 ([pspp-header]).
  - Then the dictionary records:
    - variable records (type 2): 8-byte `name`, optional `label`
    - value labels (type 3 + 4)
    - document lines (type 6, 80-character lines)
    - extension records (type 7): long variable names (subtype 13), very long strings (14), character encoding (20), long string value labels (21)
  - Then a terminator, then data ([pspp-format], [pspp-var], [pspp-vallab], [pspp-doc]).
- **Encoding:** use the character encoding record (7/20, an IANA name such as `UTF-8` or `windows-1252`), else `character_code` from the machine integer record. UTF-16 and UTF-32 don't occur ([pspp-format], [pspp-enc]).
- **Data** ([pspp-data]):
  - Uncompressed: 8-byte elements; strings are literal and space-padded.
  - Bytecode: blocks of 8 command bytes. 1–251 = number (code − bias), 252 = end, 253 = raw 8 bytes after the block, 254 = 8 spaces, 255 = system-missing. So string text sits in raw 8-byte chunks, interleaved with command blocks; all-space chunks are removed.
  - ZSAV: 24-byte zheader, zlib blocks (RFC 1950 header, e.g. `78 01`), then a ztrailer listing block offsets. Each block decompresses to bytecode data.
  - Strings over 255 bytes are split into 255-byte segments ([pspp-vls]).
- **.NET Framework fit:**
  - `BinaryReader` covers int32/flt64.
  - ZSAV: `DeflateStream` (zlib-based since 4.5, [deflate]) reads raw deflate, so skip the 2-byte zlib header (plus a 4-byte DICTID if FDICT is set, [rfc1950]). `ZLibStream` is .NET 6+ only ([zlibstream]).
  - ReadStat's ZSAV reader uses the same zheader/ztrailer structures ([readstat-zsav]).

| Subset | Effort | Risk |
|---|---|---|
| Metadata only (names, long names, variable labels, value labels, documents, file label) | Low–moderate: walk records, skipping by size×count | Low: well documented, uncompressed in every variant |
| + string data, uncompressed or bytecode | Moderate: case layout from variable widths, bytecode decoder, segments | Low–medium |
| + ZSAV | +small: per-block `DeflateStream` | Low |

**Naive byte scan:**
- Finds all metadata (stored uncompressed).
- Finds uncompressed string data.
- Misses bytecode-compressed data when a search term crosses an 8-byte chunk boundary that has command bytes between the chunks, or a removed all-space chunk.
- Finds no data at all in ZSAV files.
- Also needs the encoding from 7/20.
- Verdict: an acceptable first step if documented as "metadata plus best-effort data".

### SAS `.sas7bdat`

Sources: Shotwell/Cummins vignette (reverse-engineered, "lingering uncertainties") [sas-vignette]; ReadStat source.

- **Layout:**
  - Header, then pages of type meta, data, mix, amd ([readstat-sas.h], [sas-vignette]).
  - Layout differs between 32-bit and 64-bit files and by endianness ([sas-vignette]).
  - Column names, labels and formats sit together in the **Column Text subheader** (signature `0xFFFFFFFD`), padded to multiples of 4 with NULs. Column Name and Column Attribute subheaders point into it ([sas-vignette], [readstat-sas.h]).
- **Encoding:** the byte at header offset 70, e.g. 20 = UTF-8, 62 = wlatin1/Windows-1252, 0 = unspecified, meaning the session encoding, usually Windows-1252 ([sas-vignette], [readstat-sas.c]; offset matches `sas_header_start_t` in [readstat-sas.h]).
- **Compression:** the Column Text subheader starts with `SASYZCRL` (RLE, `COMPRESS=CHAR`) or `SASYZCR2` (RDC, `COMPRESS=BINARY`) ([readstat-sas.h], [readstat-7bdat]).
  - RLE uses 16 command types: copy, insert byte/blank/zero ([readstat-rle]).
  - RDC is LZ-style with a 16-bit prefix bitmap ([readstat-7bdat]).
  - The vignette lists `COMPRESS=BINARY` test files as still to be obtained ([sas-vignette] ToDo).
  - Encrypted files can't be read and aren't even reliably detected ([sas-vignette] ToDo).
- **Value labels** are SAS formats stored in separate catalogs (`.sas7bcat`). ReadStat has a separate reader for them ([readstat-tree]). So searching value labels means another format.

| Subset | Effort | Risk |
|---|---|---|
| Column names and labels | Moderate: header, page walk, subheader pointers (32/64-bit, endianness) | Medium: reverse-engineered |
| + uncompressed character data | Moderate–high: row layout, data/mix pages | Medium |
| + RLE / RDC | High: port ReadStat's decoders | Medium–high: few test files, edge cases |

**Naive byte scan:**
- Uncompressed: the Column Text subheader and character cells are stored as raw fixed-width bytes, so names, labels and string values can be found (decode using the offset-70 encoding).
- RLE: literal runs are broken up by control bytes and repeated characters are collapsed, so data is found only partly.
- RDC: mostly missed.
- Verdict: a reasonable first step for metadata and uncompressed data, but recall drops silently. Report compressed files as "partially searched" or skip them.

### `.sps` / `.sas`

Plain-text programs → text files; already covered by the BOM/UTF-8/1252 path.

### PDF

Format source: ISO 32000-1:2008 (PDF 1.7), from Adobe's free copy [pdf17]; § numbers below refer to it. PDF 2.0 (ISO 32000-2) was not read. "Observed" = local check on 2026-11-28 with Poppler 26.10 (`pdffonts`, `pdfinfo`) and a zlib inflate, on two files: Adobe's spec PDF itself, and a two-line text file printed to PDF by macOS (`cupsfilter`).

**Existing tools:**

| Candidate | Meets constraints? | Verdict |
|---|---|---|
| Windows Search + PDF IFilter | Index-based, like the Q1 row. The Windows Search service is disabled by default on Server 2016 ([wsearch-srv]); for 2019 **[unverified]**. Whether any PDF IFilter is registered by default on Server 2019 is **[unverified]**: no Microsoft page found says so. | **Reject.** |
| `Windows.Data.Pdf` (WinRT) | "Contains classes for converting a page in a … PDF document to an image file" ([winrt-pdf]). `PdfDocument` has `PageCount`, `IsPasswordProtected`, `GetPage` and load methods (with password); no text members ([winrt-pdfdoc]). Windows 10 device family, `UniversalApiContract` v1. Calling WinRT async APIs from 5.1 **[unverified]**. | **Reject for text.** Only useful as the renderer for OCR. |
| `Windows.Media.Ocr` | `RecognizeAsync(SoftwareBitmap)` returns lines, then words ([winrt-ocr]). `TryCreateFromUserProfileLanguages` returns null if no user language maps to an installed OCR language ([winrt-ocr-create]). Present on Server 2019, and with Swedish? **[unverified]** | **Defer.** The only built-in route for scanned PDFs; heavy. |
| Adobe Acrobat IAC/OLE | Acrobat is an OLE automation server; "Acrobat Reader also supports IAC, but does not support OLE on Windows" ([acro-sdk]). Needs paid Acrobat installed. | **Reject** (dependency, like Word COM). |
| `pdftotext` (Poppler) | Native binary, GPL-2 ([poppler-copying]). Default output is reading order with "hyphenation" undone; `-raw` keeps content-stream order; form feed between pages unless `-nopgbrk`. BUGS: for mangled font encodings "there is no way (short of OCR) to extract text" ([poppler-man]). | **Reject** (install). **Borrow** de-hyphenation and page breaks. |
| pdfgrep | Poppler-based, GPL-2.0+ ([pdfgrep-repo]). Runs the pattern over each page's whole text (`page->text()`), `-n` prefixes the page number, `-l` lists files, `--password` decrypts; says "File does not contain text" for textless files ([pdfgrep-man], [pdfgrep-src]). | **Reject** (install). **Borrow** the "no text" report. |
| ripgrep-all (`rga`) | Wraps ripgrep. Its PDF adapter "Uses pdftotext (from poppler-utils)" ([rga-readme]) and prefixes every output line with `Page N: `, counting form feeds ([rga-postproc]). AGPL-3 ([rga-license]). | **Reject.** **Borrow** line + page number. |
| MuPDF / `mutool` | Native C library and tools, AGPL-3 ([mupdf-copying]). | **Reject.** |
| PdfPig (.NET) | Apache-2.0 ([pdfpig-license]). Reads text and words ([pdfpig-readme]). Targets include `net462` ([pdfpig-csproj]). 0.1.16: the `net462` DLLs total ~5.7 MB, plus System.Memory, System.ValueTuple and Microsoft.Bcl.HashCode ([pdfpig-nuget], observed). Pre-1.0: "minor versions will change the public API without warning" ([pdfpig-readme]). | **Reject for embedding** (size). Best licence fit if a library is ever allowed. |
| iText (.NET) | "dual licensed as AGPL/Commercial software" ([itext-dotnet]). | **Reject** (licence). |
| PDFsharp | Current `LICENSE`: AGPL dual licence ([pdfsharp-license]). Text extraction isn't offered **[unverified]**. | **Reject.** |

**Format facts for building it ourselves** ([pdf17]):
- **File structure:**
  - Header `%PDF-1.x`, a body of indirect objects (`12 0 obj … endobj`), a cross-reference table, a trailer and `startxref` (§7.5.2–7.5.5).
  - Incremental updates append changed objects plus a new xref section; the old versions stay in the file (§7.5.6).
  - PDF 1.5+: cross-reference *streams* (`/Type /XRef`, §7.5.8) and *object streams* (`/Type /ObjStm`) that pack many small objects into one compressed stream (§7.5.7). Flate streams may use a PNG/TIFF predictor (§7.4.4.4).
  - Stream objects may never sit in an object stream (§7.5.7). So every content stream is visible at file level as `N G obj << … >> stream … endstream`; font dictionaries may not be.
  - PdfPig rebuilds the xref "by a brute-force search" when needed ([pdfpig-readme]), so damaged xrefs occur in practice.
- **Filters** (§7.4, Table 6):
  - Text-capable: ASCIIHex, ASCII85, LZW, Flate (PDF 1.2+), RunLength. Image-only: CCITTFax, JBIG2, DCT, JPX. Filters cascade (`/Filter [/ASCII85Decode /LZWDecode]`).
  - Flate is zlib (RFC 1950/1951, §7.4.4.1) → `DeflateStream` after the 2-byte header, as for ZSAV ([deflate], [rfc1950]). LZW, ASCII85, ASCIIHex and RunLength aren't in .NET; each is small to write.
  - Observed: both samples use only FlateDecode for non-image streams (spec PDF: 943 Flate, 128 DCT, 4 CCITT). Which filters are common in general is **[unverified]**.
- **Text operators** (§9.4):
  - `BT`/`ET` enclose a text object; never nested (Table 107).
  - Positioning: `Td`, `TD` (also sets leading), `Tm` (sets the matrix outright), `T*` (next line) (Table 108).
  - Showing: `Tj` string; `'` = `T*` + `Tj`; `"` = set word and character spacing, then `'`; `TJ` = array of strings and numbers, each number a shift in thousandths of a text-space unit (Table 109).
  - "The grouping of glyphs into strings has no significance", and strings "may be placed on the page in any order" (§9.4.3). So a word can be split over several `Tj`s or `TJ` elements (`[(A) 120 (W) 120 (A) 95 (Y again)] TJ`, Figure 46), and content order need not be reading order.
  - Text can also sit in Form XObjects (drawn with `Do`) and in Type 3 glyphs (§9.4.1 note).
- **Bytes → Unicode** (§9.10.2, in priority order):
  1. A `/ToUnicode` CMap on the font: `beginbfchar`/`beginbfrange` map codes to UTF-16BE (§9.10.3).
  2. A simple font with `MacRomanEncoding`, `WinAnsiEncoding` ("Windows Code Page 1252", Annex D Table D.1) or a `/Differences` array of standard glyph names → glyph name → Unicode via the Adobe Glyph List.
  3. A composite font with a predefined CJK CMap → external `…-UCS2` CMaps.
  - Otherwise "there is no way to determine what the character code represents" (§9.10.2). `Identity-H` strings are 2-byte glyph ids: "In the absence of a ToUnicode entry, no information would be available" (§9.10.3 Example 1).
  - In a composite font, codes are 1 to 4 bytes long, as the CMap's codespace ranges say (§9.7.6.2). So the bytes can't be decoded without parsing the font.
  - Observed: the spec PDF mixes WinAnsi fonts (no ToUnicode), an Identity-H font (with ToUnicode) and a Custom encoding (with ToUnicode). The macOS print uses one TrueType font with `MacRomanEncoding`, so `ä` is byte `0x8A`, not 1252's `0xE4`.
- **Spaces and lines:**
  - An untagged PDF needn't contain space characters: a gap may be only a `TJ` number or a new `Td`. Only Tagged PDF requires "the spacing characters that would be present to separate words" (§14.8.2.5). An extractor has to infer spaces from gaps, e.g. a gap wider than some fraction of the font size: a heuristic.
  - PDF has no line or paragraph object. A practical "line" is a run of text on one baseline. Start a new one on `T*`, `'`, `"`, on `Td`/`TD` with a non-zero y offset, and on `Tm` with a different y. The observed macOS print uses one `BT … Tm … Tj ET` per line; whether other producers (e.g. Word's PDF export) do is **[unverified]**.
  - A word hyphenated across lines, or text split by columns, is missed by a per-line test. pdftotext joins hyphenated words by default ([poppler-man]).
- **Encryption** (§7.6):
  - The Standard security handler uses RC4 (40–128-bit) or AES-128 (PDF 1.6+). The key comes from MD5 over the padded password (§7.6.3.3, Algorithm 2). "If the password string is empty …, meaning there is no user password, substitute the entire padding string", and Algorithm 6 lets a reader check for that and skip the password prompt (§7.6.3.4). So files with an empty user password open in any viewer without a prompt.
  - Each object's key is derived from its object and generation numbers (Algorithm 1). Streams are encrypted after filtering, so decrypt first, then inflate (§7.6.2).
  - AES-256 (revision 6, PDF 2.0) hashes with SHA-256/384/512 ([pdfjs-crypto]).
  - .NET Framework has `Aes`, `MD5` and `SHA256/384/512`, but **no RC4**: `SymmetricAlgorithm`'s subclasses are Aes, DES, RC2, Rijndael and TripleDES ([symalg]). RC4 by hand is a few lines. Whether the MD5 class throws on a FIPS-enforcing server is **[unverified]**.
  - Observed: Adobe's spec PDF is itself RC4-encrypted with an empty user password and copying disallowed; pdftotext extracts it without being asked for a password.
- **Scanned PDFs:** pages that only draw images have no text operators, so there is nothing to extract without OCR ([poppler-man] BUGS; pdfgrep's "File does not contain text", [pdfgrep-src]). → Skipped item.
- **Tagged PDF / ActualText:** a structure element or marked-content span may carry `/ActualText` that replaces the shown glyphs, e.g. hyphenated "Druk-" + "ker" → "Drucker" (§14.9.4). Tagged PDF also defines a logical order separate from content order (§14.8.2.3). An extractor that ignores tags still gets the shown glyphs.
- **Text outside page content** (cf. Word properties and comments): the document information dictionary's Title, Author, Subject and Keywords (§14.3.3) are text strings in PDFDocEncoding, or UTF-16BE after the bytes `FE FF` (§7.9.2.2). Annotations, form fields and bookmarks are also text. All out of scope unless decided.

**How other tools map "line" and hits:**
- pdfgrep: a hit's location is the page (index or label); the pattern runs over the whole page text ([pdfgrep-man], [pdfgrep-src]).
- ripgrep-all: a line is one pdftotext output line, labelled `Page N:` ([rga-postproc]).
- pdftotext: lines come from layout analysis; default reading order, de-hyphenated ([poppler-man]).
- For us: a line = one baseline, as above (closest to a text file's lines). Optionally also test each page's text with line breaks turned into spaces, like the second "before" view of Word paragraphs, to catch terms wrapped across lines. Hits stay file-level, so page numbers aren't needed.

| Option | Effort | Risk | Fits constraints? |
|---|---|---|---|
| (a) Naive byte scan of the raw file | Trivial | Recall near zero on compressed files (below) | Yes |
| (b) Inflate every Flate stream; test the string operands of `Tj`/`TJ`/`'`/`"` (TJ elements joined), decoded as 1252 | Low: stream finder, `DeflateStream`, string-literal parser | High and silent: misses Identity-H and custom encodings, MacRoman bytes, encrypted files, missing spaces; no line boundaries | Yes |
| (c) Minimal extractor in PowerShell: brute-force `obj` scan plus object streams (xref optional), page tree, fonts (ToUnicode, standard encodings, Differences), decryption, text operators with baseline lines | High: tokenizer, CMap parser, Latin glyph-name table, RC4/AES, LZW/ASCII85 | Medium: the spec is public and complete; only spaces and lines are heuristic; damaged real-world files | Yes; est. 40–80 KB of script **[estimate]** |
| (c') As (c), but as C# source inside the `.ps1`, compiled with `Add-Type -TypeDefinition` ([add-type51]) | As (c) | Compiles at every start; blocked in ConstrainedLanguage, where `Add-Type` "can't load arbitrary C# code" ([lang-modes]), but the tool's existing .NET calls need FullLanguage anyway. Faster byte parsing than PowerShell **[unverified, measure]** | Yes (ASCII, single file) |
| (d) Call `pdftotext` if it's on PATH | Low | Absent unless someone installs it; GPL binary | **No** (install) |
| (e) Embed PdfPig as base64 DLLs, loaded with `[Reflection.Assembly]::Load([byte[]])` ([asm-load]) | Low code | ~5.7 MB of DLLs → ~7.6 MB of base64: about 38× the ~200 KB paste budget (ADR-0001). Loading assemblies from memory may draw antivirus or AppLocker attention **[unverified]**. Pre-1.0 API | **No** (size) |
| (f) `Windows.Data.Pdf` render + `Windows.Media.Ocr` | High: WinRT from 5.1, async calls, bitmaps | OCR quality; availability and languages on the server unknown | Scanned PDFs only **[unverified]** |

**Naive byte scan:**
- Observed: `grep` finds 0 matches for "simplesearch" in the macOS-printed PDF. After inflating its page stream, the line is plain to see: `(Hello world from simplesearch …) Tj`.
- Even then, "Räksmörgås" is stored as `R\x8aksm\x9arg\x8cs` (MacRoman). A 1252 or UTF-8 scan misses every å/ä/ö, and Identity-H text contains no readable bytes at all.
- Uncompressed PDFs are rare. In them, string escapes (`\(`, octal `\344`) and `TJ` splits still break matches.
- Verdict: almost useless. Option (b) is the cheapest scan worth anything, and it fails silently, so don't ship it as a "PDF supported" claim.

## Open questions

1. **Tracked deletions (`w:delText`):** count them, using the separate "original" paragraph string described above? Recommendation: yes. The text is still in the file, and the extra string avoids phantom matches.
2. **Out-of-scope Word text:** glossary/building blocks, altChunk parts, SmartArt and chart text, `docProps` (title, author). Include any of them?
3. **Inaccessible directories:** the glossary's "skipped file" covers files only. Report unreadable *directories* in the same list?
4. **Long paths on 5.1:** does `powershell.exe` read paths over 260 characters with `LongPathsEnabled=1`? Can a `\\?\` prefix work around it? **Answered:** with `LongPathsEnabled=0` (tested Server 2019) plain reads fail and `\\?\` reads work (see [Windows 5.1 findings](#windows-51-findings-manual-loop)); the `LongPathsEnabled=1` case is untested.
5. **5.1 junction behaviour:** **Answered:** the walker does not follow junctions on 5.1; each is reported as a skipped item (see [Windows 5.1 findings](#windows-51-findings-manual-loop)).
6. **UTF-16 without a BOM** is classed as binary. Acceptable?
7. **Future `.sav`/`.sas7bdat`:** search metadata only, or also data? And how should "line" map: one line per value or label?
8. **PDF "line":** one baseline (proposed), or the whole page as pdfgrep does? Also test a page-wide view to catch terms wrapped across lines or hyphenated?
9. **What do the server's PDFs look like?** Before choosing a scope, add a counts-only probe to the self-test bundle: producers, PDF versions, filters, object/xref streams, encryption (and empty user password), Identity-H fonts without ToUnicode, pages without text (scanned). No content leaves the server.
10. **Encrypted PDFs with an empty user password:** decrypt them as viewers do (RC4 by hand, AES built in), or report them as skipped items? Ignore the "no copying" permission flag, as pdftotext does?
11. **PDF text outside page content:** Info dictionary (Title/Author/Subject/Keywords, like the Word properties), annotations/comments, form fields, bookmarks. Include any of them? And text removed by an incremental update, which stays in the file (like tracked deletions)?
12. **Windows facilities on the server:** is the Windows Search service enabled, and is a PDF IFilter registered? Do `Windows.Data.Pdf` and `Windows.Media.Ocr` load in 5.1, and is a Swedish OCR language available? These matter only if scanned PDFs must be searched.
13. **`Add-Type` C# vs pure PowerShell for a PDF parser:** measure start-up cost (compile) against parse speed on 5.1 before choosing between (c) and (c').

## Sources

- `findstr`: <https://learn.microsoft.com/en-us/windows-server/administration/windows-commands/findstr>
- `sls51`: <https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/select-string?view=powershell-5.1>
- `gci51`: <https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.management/get-childitem?view=powershell-5.1>
- `gci74`: <https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.management/get-childitem?view=powershell-7.4>
- `pwsh-fsp`: <https://github.com/PowerShell/PowerShell/blob/master/src/System.Management.Automation/namespaces/FileSystemProvider.cs> (`IsReparsePointLikeSymlink`, recursion loop)
- `pwsh-engine`: <https://github.com/PowerShell/PowerShell/blob/master/src/System.Management.Automation/engine/AutomationEngine.cs>
- `pwsh-sdk`: <https://github.com/PowerShell/PowerShell/blob/master/src/Microsoft.PowerShell.SDK/Microsoft.PowerShell.SDK.csproj>
- `ps-9126`: <https://github.com/PowerShell/PowerShell/issues/9126>
- `refsrc-enum`: <https://github.com/microsoft/referencesource/blob/main/mscorlib/system/io/filesystemenumerable.cs>
- `enumfiles`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.directory.enumeratefiles>
- `maxpath`: <https://learn.microsoft.com/en-us/windows/win32/fileio/maximum-file-path-limitation>
- `netfx-whatsnew`: <https://learn.microsoft.com/en-us/dotnet/framework/whats-new/> (".NET Framework 4.6.2 → Long path support")
- `ziparchive`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.ziparchive?view=netframework-4.8>
- `zactor`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.ziparchive.-ctor?view=netframework-4.8>
- `zipfile`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.zipfile?view=netframework-4.8>
- `package`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.packaging.package?view=netframework-4.8>
- `ecma376`: <https://ecma-international.org/publications-and-standards/standards/ecma-376/> (Part 1 5th ed. 2016; Part 2 5th ed. 2021, PDFs)
- `oxml-structure`: <https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document>
- `offmacro2`: <https://learn.microsoft.com/en-us/openspecs/office_standards/ms-offmacro2/ec97c690-7a7e-422f-8af0-d5baa7c9e385>
- `altcontent`: <https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.alternatecontent>
- `offcrypto`: <https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2995dc93-0564-468c-891a-d950464479fb>
- `dtd`: <https://learn.microsoft.com/en-us/dotnet/api/system.xml.dtdprocessing?view=netframework-4.8>
- `utf8ctor`: <https://learn.microsoft.com/en-us/dotnet/api/system.text.utf8encoding.-ctor>
- `utf8getstring`: <https://learn.microsoft.com/en-us/dotnet/api/system.text.utf8encoding.getstring?view=netframework-4.8>
- `getencoding`: <https://learn.microsoft.com/en-us/dotnet/api/system.text.encoding.getencoding>
- `codepages`: <https://learn.microsoft.com/en-us/dotnet/api/system.text.codepagesencodingprovider>
- `unicode-bom`: <https://www.unicode.org/faq/utf_bom.html#bom4>
- `git-xdiff`: <https://github.com/git/git/blob/master/xdiff-interface.c> (`buffer_is_binary`)
- `rg-guide`: <https://github.com/BurntSushi/ripgrep/blob/master/GUIDE.md#binary-data>
- `bp-strings`: <https://learn.microsoft.com/en-us/dotnet/standard/base-types/best-practices-strings>
- `icu`: <https://learn.microsoft.com/en-us/dotnet/core/extensions/globalization-icu>
- `normalize`: <https://learn.microsoft.com/en-us/dotnet/api/system.string.normalize>
- `ifilter`: <https://learn.microsoft.com/en-us/windows/win32/search/-search-ifilter-about>
- `wsearch-sql`: <https://learn.microsoft.com/en-us/windows/win32/search/-search-sql-windowssearch-entry>
- `sg-word`: <https://devblogs.microsoft.com/scripting/find-all-word-documents-that-contain-a-specific-phrase/>
- `gist`: <https://gist.github.com/mjsqu/bc16cd0e186a669d2e47eb37fe74afa5>
- `psweb-oxml`: <https://github.com/PowerShellWeb/OpenXML>
- `pspp-format`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/System-File-Format.html>
- `pspp-header`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/File-Header-Record.html>
- `pspp-var`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/Variable-Record.html>
- `pspp-vallab`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/Value-Labels-Records.html>
- `pspp-doc`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/Document-Record.html>
- `pspp-vls`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/Very-Long-String-Record.html>
- `pspp-enc`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/Character-Encoding-Record.html>
- `pspp-data`: <https://www.gnu.org/software/pspp/pspp-dev/html_node/Data-Record.html>
- `rfc1950`: <https://www.rfc-editor.org/rfc/rfc1950>
- `deflate`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.deflatestream?view=netframework-4.8>
- `zlibstream`: <https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.zlibstream>
- `sas-vignette`: <https://cran.r-project.org/web/packages/sas7bdat/vignettes/sas7bdat.pdf>
- `readstat-sas.h`: <https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas.h>
- `readstat-sas.c`: <https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas.c>
- `readstat-7bdat`: <https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas7bdat_read.c>
- `readstat-rle`: <https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas_rle.c>
- `readstat-zsav`: <https://github.com/WizardMac/ReadStat/blob/master/src/spss/readstat_zsav_read.c>
- `readstat-tree`: <https://github.com/WizardMac/ReadStat/tree/master/src/sas>
- `pdf17`: <https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/PDF32000_2008.pdf> (ISO 32000-1:2008, Adobe's free copy)
- `wsearch-srv`: <https://learn.microsoft.com/en-us/troubleshoot/windows-server/shell-experience/windows-search-is-disabled-by-default>
- `winrt-pdf`: <https://learn.microsoft.com/en-us/uwp/api/windows.data.pdf>
- `winrt-pdfdoc`: <https://learn.microsoft.com/en-us/uwp/api/windows.data.pdf.pdfdocument>
- `winrt-ocr`: <https://learn.microsoft.com/en-us/uwp/api/windows.media.ocr.ocrengine>
- `winrt-ocr-create`: <https://learn.microsoft.com/en-us/uwp/api/windows.media.ocr.ocrengine.trycreatefromuserprofilelanguages>
- `acro-sdk`: <https://opensource.adobe.com/dc-acrobat-sdk-docs/library/overview/index.html> ("Interapplication communication", "Windows support")
- `poppler-man`: <https://gitlab.freedesktop.org/poppler/poppler/-/blob/master/utils/pdftotext.1>
- `poppler-copying`: <https://gitlab.freedesktop.org/poppler/poppler/-/blob/master/COPYING>
- `pdfgrep-man`: <https://pdfgrep.org/doc.html>
- `pdfgrep-src`: <https://gitlab.com/pdfgrep/pdfgrep/-/blob/master/src/search.cc>
- `pdfgrep-repo`: <https://gitlab.com/pdfgrep/pdfgrep> (licence GPL-2.0+ per the project's metadata)
- `rga-readme`: <https://github.com/phiresky/ripgrep-all>
- `rga-postproc`: <https://github.com/phiresky/ripgrep-all/blob/master/src/adapters/postproc.rs> (`postprocpagebreaks`)
- `rga-license`: <https://github.com/phiresky/ripgrep-all/blob/master/LICENSE.md>
- `mupdf-copying`: <https://github.com/ArtifexSoftware/mupdf/blob/master/COPYING>
- `pdfpig-readme`: <https://github.com/UglyToad/PdfPig>
- `pdfpig-license`: <https://github.com/UglyToad/PdfPig/blob/master/LICENSE>
- `pdfpig-csproj`: <https://github.com/UglyToad/PdfPig/blob/master/src/UglyToad.PdfPig/UglyToad.PdfPig.csproj>
- `pdfpig-nuget`: <https://www.nuget.org/packages/PdfPig/0.1.16> (package `lib/net462` contents and dependencies)
- `itext-dotnet`: <https://github.com/itext/itext-dotnet>
- `pdfsharp-license`: <https://github.com/empira/PDFsharp/blob/master/LICENSE>
- `pdfjs-crypto`: <https://github.com/mozilla/pdf.js/blob/master/src/core/crypto.js> (`PDF20`, revision 6)
- `symalg`: <https://learn.microsoft.com/en-us/dotnet/api/system.security.cryptography.symmetricalgorithm?view=netframework-4.8>
- `add-type51`: <https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/add-type?view=powershell-5.1>
- `lang-modes`: <https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_language_modes?view=powershell-5.1>
- `asm-load`: <https://learn.microsoft.com/en-us/dotnet/api/system.reflection.assembly.load?view=netframework-4.8>

<!-- link definitions -->
[findstr]: https://learn.microsoft.com/en-us/windows-server/administration/windows-commands/findstr
[sls51]: https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/select-string?view=powershell-5.1
[gci51]: https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.management/get-childitem?view=powershell-5.1
[gci74]: https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.management/get-childitem?view=powershell-7.4
[pwsh-fsp]: https://github.com/PowerShell/PowerShell/blob/master/src/System.Management.Automation/namespaces/FileSystemProvider.cs
[pwsh-engine]: https://github.com/PowerShell/PowerShell/blob/master/src/System.Management.Automation/engine/AutomationEngine.cs
[pwsh-sdk]: https://github.com/PowerShell/PowerShell/blob/master/src/Microsoft.PowerShell.SDK/Microsoft.PowerShell.SDK.csproj
[ps-9126]: https://github.com/PowerShell/PowerShell/issues/9126
[refsrc-enum]: https://github.com/microsoft/referencesource/blob/main/mscorlib/system/io/filesystemenumerable.cs
[enumfiles]: https://learn.microsoft.com/en-us/dotnet/api/system.io.directory.enumeratefiles
[maxpath]: https://learn.microsoft.com/en-us/windows/win32/fileio/maximum-file-path-limitation
[netfx-whatsnew]: https://learn.microsoft.com/en-us/dotnet/framework/whats-new/
[ziparchive]: https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.ziparchive?view=netframework-4.8
[zactor]: https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.ziparchive.-ctor?view=netframework-4.8
[zipfile]: https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.zipfile?view=netframework-4.8
[package]: https://learn.microsoft.com/en-us/dotnet/api/system.io.packaging.package?view=netframework-4.8
[ecma376]: https://ecma-international.org/publications-and-standards/standards/ecma-376/
[oxml-structure]: https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document
[offmacro2]: https://learn.microsoft.com/en-us/openspecs/office_standards/ms-offmacro2/ec97c690-7a7e-422f-8af0-d5baa7c9e385
[altcontent]: https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.alternatecontent
[offcrypto]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2995dc93-0564-468c-891a-d950464479fb
[dtd]: https://learn.microsoft.com/en-us/dotnet/api/system.xml.dtdprocessing?view=netframework-4.8
[utf8ctor]: https://learn.microsoft.com/en-us/dotnet/api/system.text.utf8encoding.-ctor
[utf8getstring]: https://learn.microsoft.com/en-us/dotnet/api/system.text.utf8encoding.getstring?view=netframework-4.8
[getencoding]: https://learn.microsoft.com/en-us/dotnet/api/system.text.encoding.getencoding
[codepages]: https://learn.microsoft.com/en-us/dotnet/api/system.text.codepagesencodingprovider
[unicode-bom]: https://www.unicode.org/faq/utf_bom.html#bom4
[git-xdiff]: https://github.com/git/git/blob/master/xdiff-interface.c
[rg-guide]: https://github.com/BurntSushi/ripgrep/blob/master/GUIDE.md#binary-data
[bp-strings]: https://learn.microsoft.com/en-us/dotnet/standard/base-types/best-practices-strings
[icu]: https://learn.microsoft.com/en-us/dotnet/core/extensions/globalization-icu
[normalize]: https://learn.microsoft.com/en-us/dotnet/api/system.string.normalize
[ifilter]: https://learn.microsoft.com/en-us/windows/win32/search/-search-ifilter-about
[wsearch-sql]: https://learn.microsoft.com/en-us/windows/win32/search/-search-sql-windowssearch-entry
[sg-word]: https://devblogs.microsoft.com/scripting/find-all-word-documents-that-contain-a-specific-phrase/
[gist]: https://gist.github.com/mjsqu/bc16cd0e186a669d2e47eb37fe74afa5
[psweb-oxml]: https://github.com/PowerShellWeb/OpenXML
[pspp-format]: https://www.gnu.org/software/pspp/pspp-dev/html_node/System-File-Format.html
[pspp-header]: https://www.gnu.org/software/pspp/pspp-dev/html_node/File-Header-Record.html
[pspp-var]: https://www.gnu.org/software/pspp/pspp-dev/html_node/Variable-Record.html
[pspp-vallab]: https://www.gnu.org/software/pspp/pspp-dev/html_node/Value-Labels-Records.html
[pspp-doc]: https://www.gnu.org/software/pspp/pspp-dev/html_node/Document-Record.html
[pspp-vls]: https://www.gnu.org/software/pspp/pspp-dev/html_node/Very-Long-String-Record.html
[pspp-enc]: https://www.gnu.org/software/pspp/pspp-dev/html_node/Character-Encoding-Record.html
[pspp-data]: https://www.gnu.org/software/pspp/pspp-dev/html_node/Data-Record.html
[rfc1950]: https://www.rfc-editor.org/rfc/rfc1950
[deflate]: https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.deflatestream?view=netframework-4.8
[zlibstream]: https://learn.microsoft.com/en-us/dotnet/api/system.io.compression.zlibstream
[sas-vignette]: https://cran.r-project.org/web/packages/sas7bdat/vignettes/sas7bdat.pdf
[readstat-sas.h]: https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas.h
[readstat-sas.c]: https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas.c
[readstat-7bdat]: https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas7bdat_read.c
[readstat-rle]: https://github.com/WizardMac/ReadStat/blob/master/src/sas/readstat_sas_rle.c
[readstat-zsav]: https://github.com/WizardMac/ReadStat/blob/master/src/spss/readstat_zsav_read.c
[readstat-tree]: https://github.com/WizardMac/ReadStat/tree/master/src/sas
[pdf17]: https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/PDF32000_2008.pdf
[wsearch-srv]: https://learn.microsoft.com/en-us/troubleshoot/windows-server/shell-experience/windows-search-is-disabled-by-default
[winrt-pdf]: https://learn.microsoft.com/en-us/uwp/api/windows.data.pdf
[winrt-pdfdoc]: https://learn.microsoft.com/en-us/uwp/api/windows.data.pdf.pdfdocument
[winrt-ocr]: https://learn.microsoft.com/en-us/uwp/api/windows.media.ocr.ocrengine
[winrt-ocr-create]: https://learn.microsoft.com/en-us/uwp/api/windows.media.ocr.ocrengine.trycreatefromuserprofilelanguages
[acro-sdk]: https://opensource.adobe.com/dc-acrobat-sdk-docs/library/overview/index.html
[poppler-man]: https://gitlab.freedesktop.org/poppler/poppler/-/blob/master/utils/pdftotext.1
[poppler-copying]: https://gitlab.freedesktop.org/poppler/poppler/-/blob/master/COPYING
[pdfgrep-man]: https://pdfgrep.org/doc.html
[pdfgrep-src]: https://gitlab.com/pdfgrep/pdfgrep/-/blob/master/src/search.cc
[pdfgrep-repo]: https://gitlab.com/pdfgrep/pdfgrep
[rga-readme]: https://github.com/phiresky/ripgrep-all
[rga-postproc]: https://github.com/phiresky/ripgrep-all/blob/master/src/adapters/postproc.rs
[rga-license]: https://github.com/phiresky/ripgrep-all/blob/master/LICENSE.md
[mupdf-copying]: https://github.com/ArtifexSoftware/mupdf/blob/master/COPYING
[pdfpig-readme]: https://github.com/UglyToad/PdfPig
[pdfpig-license]: https://github.com/UglyToad/PdfPig/blob/master/LICENSE
[pdfpig-csproj]: https://github.com/UglyToad/PdfPig/blob/master/src/UglyToad.PdfPig/UglyToad.PdfPig.csproj
[pdfpig-nuget]: https://www.nuget.org/packages/PdfPig/0.1.16
[itext-dotnet]: https://github.com/itext/itext-dotnet
[pdfsharp-license]: https://github.com/empira/PDFsharp/blob/master/LICENSE
[pdfjs-crypto]: https://github.com/mozilla/pdf.js/blob/master/src/core/crypto.js
[symalg]: https://learn.microsoft.com/en-us/dotnet/api/system.security.cryptography.symmetricalgorithm?view=netframework-4.8
[add-type51]: https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.utility/add-type?view=powershell-5.1
[lang-modes]: https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_language_modes?view=powershell-5.1
[asm-load]: https://learn.microsoft.com/en-us/dotnet/api/system.reflection.assembly.load?view=netframework-4.8
