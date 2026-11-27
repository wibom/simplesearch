# Status

| Item | Waiting on | Since | Next | Tickets |
|------|-----------|-------|------|---------|
| #8 Windows check | user | 2026-11-27 | Run `dist/simplesearch-selftest.ps1` on Windows 5.1 (expect 81 cases; tool SHA-256 528631FC…), paste output back | #8 |
| v1 implementation | agent | 2026-11-27 | Start #10 (progress, README, known limits; add paragraph-mark limit from #8) in a fresh session | #10 |
| Real Word sample cases | queue | 2026-11-27 | Samples in `tests/fixtures/real/` (gitignored); local cases file | #9 |
| v1 Windows acceptance + tag | queue | 2026-11-27 | User runs full bundle on Windows 5.1 | #11 |

## Done recently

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
