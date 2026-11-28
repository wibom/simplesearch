# simplesearch

Lists every file under a directory that contains a piece of text, including inside Word documents
(.docx, .docm). One PowerShell script, nothing to install.

New to PowerShell? Start with the [simple guide](simple-guide.md).

It prints the full path of every file that holds the search term (a *hit*), one per line. Letter case is
ignored and the term is taken literally (no wildcards, no regular expressions). The term must sit within
one line of a text file, or one paragraph of a Word document.

What is searched:

- **Text files**: any file that does not look binary. Read as UTF-8, UTF-16 or UTF-32 when it starts with
  a byte order mark (BOM); without one, as UTF-8 if valid, else as Windows-1252.
- **Word documents** (.docx, .docm): body, headers, footers, footnotes, endnotes, comments, text boxes,
  and the title, subject, author and keywords properties. Under tracked changes, each paragraph is
  searched both as it is now and as it was before the changes.
- Hidden and system files, at any depth below the search root.

## Usage

```
.\simplesearch.ps1 [-Path] <search root> [-Term] <search term> [-Include <patterns>] [-ShowSkipped]
.\simplesearch.ps1 -Version
```

- `-Path`: the directory to search, with all its subdirectories. A local or UNC path (`\\server\share\dir`).
- `-Term`: the text to look for.
- `-Include`: search only files whose names match one of these wildcard patterns (`*` and `?`),
  separated by commas; letter case is ignored. Other files are neither searched nor reported.
- `-ShowSkipped`: list every skipped item on stderr, not just their number (see below).
- `-Version`: print the tool version.

`Get-Help .\simplesearch.ps1 -Full` shows the same in the console.

## Examples

```
.\simplesearch.ps1 C:\data "quick brown"
```
Lists every file under C:\data containing "quick brown".

```
.\simplesearch.ps1 \\server\share\project "quick brown" -Include *.sps,*.txt
```
Searches only SPSS syntax and text files under a network share.

```
.\simplesearch.ps1 C:\data "quick brown" | Out-File hits.txt
```
Saves the list of hits to a file.

```
powershell -NoProfile -File C:\tools\simplesearch.ps1 C:\data "quick brown" -ShowSkipped > hits.txt 2> skipped.txt
```
From cmd.exe: saves hits and skipped items to two files; `%ERRORLEVEL%` is the exit code.

```
.\simplesearch.ps1 -Version
```
Prints the tool version.

## Output and exit codes

- **stdout**: hits only, full paths, one per line, each file at most once. Safe to pipe.
- **stderr**: anything that could not be searched is a *skipped item*; the search carries on. After the
  search, one line counts the skipped items by reason, most first (nothing skipped: no line):
  ```
  simplesearch: 3 items not searched (binary: 2; access denied: 1); add -ShowSkipped to list them
  ```
  With `-ShowSkipped`, each skipped item is also listed, one line each, before that line (which then
  ends after the counts):
  ```
  skipped <file|directory> (<reason>): <full path>
  ```
  Reasons include `binary`, `legacy .doc format, not supported`, `not a valid Word document`,
  `encrypted, or in legacy .doc format`, `access denied`, `path too long` and `link, not followed`.
  When the tool runs inside a PowerShell session, these lines go straight to the console: `2>` does not
  catch them. To save them, run the tool as its own process from cmd.exe (see the examples).
- **Progress**: a search that takes longer than a second shows a progress bar with the number of files
  scanned so far. It never appears on stdout or stderr.

| Exit code | Meaning |
|-----------|---------|
| 0 | At least one hit |
| 1 | No hit |
| 2 | Error: bad arguments, search root not found, empty search term |

## Requirements

- Windows PowerShell 5.1 (built into Windows 10, Windows 11 and Windows Server 2016 and later).
- .NET Framework 4.5 or later (every supported Windows 10/11 and Windows Server 2016 or later has 4.6.2+).
- FullLanguage mode. Check with `$ExecutionContext.SessionState.LanguageMode`. Where AppLocker or WDAC
  enforce Constrained Language mode, the tool runs only if the policy allows it (e.g. by path or by
  signature: see signing below); an allowed script runs in FullLanguage.
- Execution policy RemoteSigned or looser. Check with `Get-ExecutionPolicy -List`.

## Installing

Download `simplesearch.ps1` from the [latest release](https://github.com/wibom/simplesearch/releases/latest)
and copy it (and this README) to any directory, e.g. `C:\tools`. Nothing else is needed.

**Verify the copy.** Compare its SHA-256 with the one published with the release (its git tag):

```
Get-FileHash C:\tools\simplesearch.ps1 -Algorithm SHA256
```

Copy the file as it is. It is published as plain ASCII with Windows (CRLF) line endings: copying it to
Windows or pasting it into Notepad and saving keeps those bytes. Anything that changes the line endings
(e.g. a checkout or transfer that turns them into LF) or the encoding changes the hash.

**Unblock it.** A file that arrived by download, e-mail or from another computer may carry a
"downloaded from the internet" mark. Under RemoteSigned, PowerShell then refuses to run it unless it is
signed. After verifying the hash, remove the mark:

```
Unblock-File C:\tools\simplesearch.ps1
```

**Or sign it (for the environment admin).** Where unblocking is not wanted, sign the verified file with a
code-signing certificate whose root is trusted on the machines, and put the certificate in their Trusted
Publishers store (otherwise PowerShell asks before running it, and `-NonInteractive` fails):

```
$cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Select-Object -First 1
Set-AuthenticodeSignature C:\tools\simplesearch.ps1 -Certificate $cert
```

Signing adds a signature block to the file, so its SHA-256 changes: verify the hash before signing. Without
a timestamp (`-TimestampServer`, which needs a reachable time-stamping service) the signature stops being
valid when the certificate expires; sign again then. Neither way needs a looser execution policy.

## Safety

The tool only reads. It makes no network calls of its own (a UNC search root is read like any other
directory), writes no files, and changes no settings (not even the console's encoding).

## Known limits

What is not searched:

- **Legacy .doc files**: skipped items. Save them as .docx to search them.
- **Encrypted (password-protected) Word documents**: skipped items.
- **SPSS (.sav, .zsav) and SAS (.sas7bdat) data**: binary, so skipped items. SPSS syntax (.sps) and SAS
  programs (.sas) are text files and are searched.
- **Zip archives** are not opened, nor are other Office files (.xlsx, .pptx, .dotx) or PDF files: they
  are usually skipped as binary.
- **UTF-16 or UTF-32 text without a BOM** looks binary and is skipped.
- **Parts of Word documents**: glossary/building blocks, charts, SmartArt, embedded documents
  (alt-chunks) and embedded objects; field codes; properties other than title, subject, author and keywords.
- **Directory links** of any kind (junctions, symbolic links, DFS links, OneDrive folders) are not
  followed. Each is a skipped item (`link, not followed`); search it as its own search root if
  needed. Symbolic links to files are read.
- **Word owner files**: every file whose name starts with `~$` is ignored, whatever its extension.
- **Long paths**: Windows PowerShell 5.1 cannot read a file path of 260 characters or more (248 for a
  directory): skipped items (`path too long`).

How matching works:

- **A hit must sit within one line.** A phrase split across two lines of a text file, two paragraphs of a
  Word document, or a manual line break (Shift+Enter) is not found.
- **Tracked changes**: text that was inserted and then deleted is in neither version of the paragraph, so
  it is not found. A deleted or inserted paragraph break is not followed: a phrase spanning it is not found.
- **Letter case** is ignored letter by letter (Å = å), but nothing else is folded: `a` does not find `å`,
  and `ss` does not find `ß`.
- **Text in other code pages**: a text file without a BOM that is not valid UTF-8 is read as
  Windows-1252. Text saved in another code page (e.g. an old DOS program's OEM 850) may then not match
  its letters outside plain ASCII.

Command line:

- `Get-Help` shows no SYNTAX or PARAMETERS sections and parameter names are not tab-completed: the tool
  reads its arguments itself, so that every bad command line exits 2. The help text describes the parameters.
- Parameter names cannot be abbreviated (`-Inc` is not `-Include`).
- A search term that is exactly a parameter name (`-Path`, `-Term`, `-Include`, `-Version`, in any letter
  case) needs a special form, which depends on how the tool is run:
  - in a PowerShell session: `.\simplesearch.ps1 C:\data -Term:-Path`
  - from cmd.exe (`powershell -File`): `powershell -NoProfile -File C:\tools\simplesearch.ps1 C:\data -- -Path`

  Every argument after `--` is a value. (In a session PowerShell removes the `--` itself, and
  `powershell -File` drops the colon of `-Term:-Path`, so neither form works both ways.)
- `-Include` patterns are PowerShell wildcards: `[...]` is a character range, so a literal `[` needs a
  backtick: ``-Include 'report`[1].txt'``.
- When the tool runs as its own process (`powershell -File ...` from cmd.exe or another program), hits are
  printed in the console's code page (e.g. 850). Characters outside it (e.g. €, Chinese) print as `?`.
  Piping inside PowerShell is not affected.

## Development

Issues and specs are kept in a private tracker, so `#N` references in commits and docs do not refer to
GitHub issues. Tests: see [tests/README.md](tests/README.md).

## Licence

[MIT](LICENSE)
