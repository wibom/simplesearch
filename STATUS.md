# Status

| Item | Waiting on | Since | Next | Tickets |
|------|-----------|-------|------|---------|
| Simple guide for first-time users (`simple-guide.md`) | user | 2026-11-28 | Try every command in the guide on the server, report back; then close #16 | #16 |
| Post-v1 ideas stub (SPSS/SAS metadata, PDF on demand; distribution done) | user | 2026-11-27 | Nothing until users ask; then split the wanted idea into a ticket | #15 |

## Done recently

- 2026-11-28: **Published on GitHub**: github.com/wibom/simplesearch (public, MIT, issues off; remote `github`, Gitea stays origin); release v1.0.0 with tool + SHA-256 (download checked); guide/README link to releases/latest
- 2026-11-28: #16 built: `simple-guide.md` (maintainer set-up via Notepad paste + hash check, opening PowerShell, examples, searched / not searched, tips, error help), README links it (+ PDF in Known limits); runner checks the guide's commands use the tool's parameters; Docker 103 pass / 6 not run; boxes 1-6 ticked
- 2026-11-28: Distribution decided: public GitHub Releases + one shared copy on the (offline) server kept by one named colleague; #16 guide split into maintainer set-up + usage; recorded in #15/#16
- 2026-11-28: #15 triaged: simple guide split out to #16 (`ready-for-agent`); other ideas stay in #15
- 2026-11-28: PDF section added to research note: no tool/library fits (install, AGPL, or PdfPig ~5.7 MB); own minimal extractor = high effort, medium risk; probe server PDFs first; open questions 8-13
- 2026-11-27: #1 (v1 spec) closed; nothing open. Idea not ticketed: `subst` drive as long-path workaround (untested)
- 2026-11-27: #14 (long paths via `\\?\`) closed wontfix: documented limit, counted in summary; reopen if `path too long` is common
- 2026-11-27: **v1.0.0 tagged + pushed** (70f75a6, tool SHA-256 `68447AC2…`); README steps pass on server; #11 closed
- 2026-11-27: README hash check failed on server: copy had CRLF, repo LF → tool now stored CRLF byte for byte (`.gitattributes -text`), runner checks ASCII + CRLF; tool SHA-256 now `68447AC2…` (matches server copy); Docker 102 / 6 not run, bundle 101 / 7 (built 19:32 UTC)
- 2026-11-27: Windows 5.1 round 105/105 PASS (Server 2019, sv-SE) on #13 bundle, SHA + payload match; #13 closed
- 2026-11-27: #13 built: skipped items counted, one summary line by reason (also before an unexpected exit 2), `-ShowSkipped` lists them; runner adds the switch to search cases and checks the summary against the listed items; Docker 101 pass / 6 not run, bundle 100 / 7
- 2026-11-27: README examples tried on server: all work (pipe needs `| Out-File <file>`, not `| <file>`); UNC example not tried (no share access; self-test UNC case via `\\localhost\C$` passes)
- 2026-11-27: README check on server stopped short: stderr flooded by skipped items (in-session `[Console]::Error`, can't redirect) → #13 filed (blocks #11); `\\?\` long-path ticket #14 filed (post-v1)
- 2026-11-27: Windows 5.1 round 99/99 PASS on 1.0.0 bundle (Server 2019, sv-SE), SHA + payload match; probe: LongPathsEnabled=0, plain long read fails, `\\?\` read works → research note Q4/Q5 answered; #11 boxes 1-3 ticked
- 2026-11-27: #11 agent part: version 1.0.0, long-path + junction findings in research note (long-path question partly open), `long path probe:` note added to Windows runtime fixtures, bundle rebuilt; Docker 95 pass / 6 not run, bundle 94 / 7
- 2026-11-27: Windows 5.1 round 99/99 PASS (Server 2019, sv-SE): #9 confirmed (fixtures generated on server, 10 real cases); first paste was the stale 14:16 bundle, unnoticed by tool SHA → `bundle:` header line added
- 2026-11-27: #9 closed: 10 real-sample cases (local `tests/fixtures/real/Cases.psd1`, gitignored), NOT RUN notice when absent; bundle ships `New-Fixtures.ps1` instead of 300 prebuilt fixtures (160 → 129 KB with samples); generators syntax-checked for 5.1; Docker 95 pass / 6 not run, bundle 94 / 7
- 2026-11-27: Windows 5.1 round 88/88 PASS twice (Server 2019, sv-SE): #12 `--` survives -File, session `-Term:-Path` works; #12 closed
- 2026-11-27: #12 built: `-Term:-Path` (session) and `-- -Path` (-File) both work; lone trailing `--` still a term; Docker 84 pass / 6 not run
- 2026-11-27: Windows 5.1 round 82/82 PASS (Server 2019, sv-SE): #10 progress delay confirmed (quick search: no bar; long: 8 updates in 3.1 s, one steady bar)
- 2026-11-27: 5.1 round 81/81 PASS (#10); flicker seen → progress bar now only after 1 s of searching (quick/long cases)
- 2026-11-27: #10 closed: throttled Write-Progress (case via in-process run), README.md, help examples checked against README; Docker 77 pass / 6 not run; review found `-Term:-Path` broken → #12
- 2026-11-27: Windows 5.1 round 80/80 PASS (Server 2019, sv-SE): #8 tracked changes confirmed (12 cases)
- 2026-11-27: #8 closed: tracked changes, each paragraph tested now + before (del/moveFrom vs ins/moveTo; ins-then-del text in neither); deleted/inserted paragraph marks not followed (known limit); Docker 75 pass / 6 not run
- 2026-11-27: Windows 5.1 round 68/68 PASS (Server 2019, sv-SE): #7 parts, properties, text boxes, field codes, Strict confirmed
- 2026-11-27: #7 closed: headers, footers, footnotes, endnotes, comments, core props (title/subject/author/keywords; not app.xml), text box / field code / Strict cases; Docker 63 pass / 6 not run
- 2026-11-27: Windows 5.1 round 57/57 PASS (Server 2019, sv-SE): #4 long path ('path too long'), #6 Word reader, #5 encodings/binary/NFC all confirmed
- 2026-11-27: #5 closed: head classifier (BOM, NUL in 8 KB = binary), strict UTF-8 → 1252 retry, NFC on term/lines/paragraphs; Docker 52 pass / 6 not run
- 2026-11-27: #6 closed: Word body text (content-type part pick, paragraph stack, .doc/OLE/invalid skipped); Docker 43 pass / 6 not run
- 2026-11-27: #4 closed: Windows 5.1 round 33/33 PASS (Server 2019, sv-SE); 5.1 can't read >260-char paths (skipped item)
- 2026-11-27: #4 built (own walker, -Include, skipped items, args parsed by hand per ADR-0002, dir links reported as skipped); Docker 28 pass / 6 Windows-only not run
- 2026-11-27: #3 closed: first 5.1 round 15/15 PASS (Server 2019, sv-SE, OEM 850, RemoteSigned)
- 2026-11-27: #2 tracer bullet closed (tool + Docker self-test loop, 14 cases pass); Windows notes handed to #3
- 2026-11-27: 10 tickets published (#2–#11, native Gitea dependencies, `Part of #1`)
- 2026-11-27: Spec published (Gitea #1, `ready-for-agent`); research note committed; grilling Q26–Q30 settled

- 2026-11-27: Grilling done; GLOSSARY.md, ADR-0001 (test strategy), agent-skills setup committed
- 2026-11-27: 5 triage labels created in Gitea
- 2026-11-27: `git init`, remote `origin` → local Gitea `tools/simplesearch`, `main` pushed
