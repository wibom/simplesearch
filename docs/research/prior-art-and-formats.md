# Prior art, techniques and future formats

Research for `simplesearch.ps1`. Researched 2026-11-27. Uses GLOSSARY terms (search root, search term, line, hit, text file, Word document, skipped file).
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

## Open questions

1. **Tracked deletions (`w:delText`):** count them, using the separate "original" paragraph string described above? Recommendation: yes. The text is still in the file, and the extra string avoids phantom matches.
2. **Out-of-scope Word text:** glossary/building blocks, altChunk parts, SmartArt and chart text, `docProps` (title, author). Include any of them?
3. **Inaccessible directories:** the glossary's "skipped file" covers files only. Report unreadable *directories* in the same list?
4. **Long paths on 5.1:** does `powershell.exe` read paths over 260 characters with `LongPathsEnabled=1`? Can a `\\?\` prefix work around it? **Answered:** with `LongPathsEnabled=0` (tested Server 2019) plain reads fail and `\\?\` reads work (see [Windows 5.1 findings](#windows-51-findings-manual-loop)); the `LongPathsEnabled=1` case is untested.
5. **5.1 junction behaviour:** **Answered:** the walker does not follow junctions on 5.1; each is reported as a skipped item (see [Windows 5.1 findings](#windows-51-findings-manual-loop)).
6. **UTF-16 without a BOM** is classed as binary. Acceptable?
7. **Future `.sav`/`.sas7bdat`:** search metadata only, or also data? And how should "line" map: one line per value or label?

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
