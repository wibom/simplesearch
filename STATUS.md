# Status

| Item | Waiting on | Since | Next | Tickets |
|------|-----------|-------|------|---------|
| Long-path skip reason on 5.1 | queue | 2026-11-27 | Next Windows bundle run (any ticket): 'long path' case must PASS with reason 'path too long' | #4 |
| Word reader on 5.1 | queue | 2026-11-27 | Next Windows bundle run: all 'word:' cases must PASS (ZipArchive/XmlReader untested on 5.1) | #6 |
| v1 implementation | agent | 2026-11-27 | Start #5 (encodings, NFC; cover Word path too) in a fresh session | #5 |
| Real Word sample cases | queue | 2026-11-27 | Samples in `tests/fixtures/real/` (gitignored); local cases file | #9 |
| v1 Windows acceptance + tag | queue | 2026-11-27 | User runs full bundle on Windows 5.1 | #11 |

## Done recently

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
