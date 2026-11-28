# Tests

One seam: the command line. `Invoke-SelfTest.ps1` regenerates the fixture search roots (`New-Fixtures.ps1`; `-UseExistingFixtures` reuses them), runs `simplesearch.ps1` as a child PowerShell process for every case in `Cases.psd1` and the local real-samples cases (progress and `Session` cases in-process; both below), and prints one PASS/FAIL line per case plus a summary. Exit 0 = all pass. See ADR-0001.

## Docker loop (Mac, pwsh 7, arm64)

From the repo root:

```sh
docker run --rm -v "$PWD:/src:ro" -w /src mcr.microsoft.com/powershell:7.5-azurelinux-3.0-arm64 pwsh -NoProfile -File tests/Invoke-SelfTest.ps1
```

The repo is mounted read-only; fixtures are written to the container's temp directory. Add `-Only '<wildcard>'` (e.g. `-Only 'binary*'`) to run just the matching cases.

## Windows loop (Windows PowerShell 5.1, by hand)

Build the paste-able bundle (writes `dist/simplesearch-selftest.ps1`, prints the tool's SHA-256):

```sh
docker run --rm -v "$PWD:/src" -w /src mcr.microsoft.com/powershell:7.5-azurelinux-3.0-arm64 pwsh -NoProfile -File build/Build-SelfTestBundle.ps1
```

The bundle is ASCII: the tool, runner, cases, fixture generators and (when present) the real samples with their cases sit in one base64 zip behind a short bootstrap. The fixtures are generated on the server, not shipped: 300 small files would not fit the ~200 KB paste budget beside the real samples. The build warns over 200 KB. On the Windows server: paste it into Notepad, save as `simplesearch-selftest.ps1`, run `powershell -NoProfile -File .\simplesearch-selftest.ps1`, and paste the whole output back. It extracts and generates the fixtures in a temp directory and removes it afterwards.

The report header gives the tool version, the SHA-256 of the tool that actually ran, the bundle's build time and payload SHA-256 (compare both with the build output: the tool hash alone misses a stale bundle when only tests changed), PowerShell, OS build, culture, code pages, language mode and execution policy. To check the bundle itself in Docker: `pwsh -NoProfile -File dist/simplesearch-selftest.ps1` in the container above.

## Run-time fixtures and platform-only cases

Links, ACLs, file attributes and paths over 260 characters depend on the machine under test, so `New-RuntimeFixtures.ps1` adds them there after the regular fixtures, and undoes them at the end (5.1's `Remove-Item -Recurse` follows junctions). Anything it cannot create is printed as a `note:` line at the top of the report. Once the long file is in place on Windows, it also prints a `note: long path probe:` line: the `LongPathsEnabled` registry value and whether a plain and a `\\?\`-prefixed read of the long file work (research note, open question 4). Cases marked `OnlyOn = 'Windows'` (junctions, attributes, access denied, long path, UNC root via `\\localhost\<drive>$`) or `OnlyOn = 'Unix'` print `NOT RUN` with the reason elsewhere; the summary counts them. `links-target` is not a search root of its own: it is the target the link fixtures point out of their root to. A case's tool run is killed after 120 s (a followed loop fails instead of hanging).

## Real Word samples (local only)

Real Word-authored documents live in `tests/fixtures/real/` with their own `Cases.psd1` beside them; the whole directory is gitignored and never committed. Their cases use the keys of `tests/Cases.psd1`, with paths relative to that directory: `Root = ''` is the directory itself, and `Include = @('*.docx')` keeps the cases file out of the search (a term from a case would otherwise hit it). Names are reported with a `real: ` prefix. When the directory or its `Cases.psd1` is missing, the report prints one `NOT RUN  real samples (...)` line and still passes. The build embeds the directory (minus `~$` owner files and dot files) when its `Cases.psd1` exists, and prints what it took. `-RealRoot` points the runner at another directory. A real case with `Unc` fails (the UNC root is the generated fixtures').

## Adding a case

Add a fixture in `New-Fixtures.ps1` (its own top-level directory = its own search root) and a row in `Cases.psd1` (its header lists the keys). Expected hits and skipped items are `/`-separated paths relative to the fixture root; hits are compared order-insensitively, duplicates fail. Search cases run with `-ShowSkipped`, so skipped items are checked by path; `ShowSkipped = $false` runs one without it, checking only their number. In a case that exits 0 or 1, stderr may hold skipped items and the summary line only, and the summary must count the listed items by reason. Progress is drawn by the console host and never reaches a redirected stream, so a case with a `Progress` key also runs the tool in a runspace of the runner, where `Write-Progress` records can be read; such a case must have no skipped items (in-process, they would print into the report). A case with a `Session` key runs only that way: its text is typed after the tool (and its quoted root, term and `-Include`) for PowerShell's own parser to split, which differs from `-File` (see ADR-0002); it must expect no skipped items and no error, since stderr is not captured. Besides the cases, the runner checks the tool and the fixture generators for 7-only syntax and, when `README.md` sits beside the tool (not in the bundle), that every help example's command line appears in it. When `simple-guide.md` sits beside the tool, it checks that each of the guide's `.\simplesearch.ps1` lines parses and names only the tool's parameters. Keep `Cases.psd1` saved as UTF-8 with BOM (5.1 reads BOM-less files as ANSI); keep the `.ps1` scripts ASCII (`[char]0xE4` for non-ASCII). `simplesearch.ps1` itself is stored with CRLF line endings, byte for byte as released (`.gitattributes`: `-text`), so its published SHA-256 matches a Notepad paste or a copy on Windows; the runner checks both.

Test scripts must stay Windows PowerShell 5.1-compatible: they also run on Windows via the self-test bundle.
