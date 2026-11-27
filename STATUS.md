# Status

| Item | Waiting on | Since | Next | Tickets |
|------|-----------|-------|------|---------|
| First 5.1 round | user | 2026-11-27 | Build bundle (cmd in `tests/README.md`), paste `dist/simplesearch-selftest.ps1` into Notepad on Windows server, run `powershell -NoProfile -File .\simplesearch-selftest.ps1` from a console, paste report back | #3 |
| v1 implementation | agent | 2026-11-27 | Pick next of #4–#6 (read #4 comments first) | #4–#6 |
| Real Word sample cases | queue | 2026-11-27 | Samples in `tests/fixtures/real/` (gitignored); local cases file | #9 |
| v1 Windows acceptance + tag | queue | 2026-11-27 | User runs full bundle on Windows 5.1 | #11 |

## Done recently

- 2026-11-27: #3 bundle built (15/15 in Docker, 11.9 KB); only the Windows run is left
- 2026-11-27: #2 tracer bullet closed (tool + Docker self-test loop, 14 cases pass); Windows notes handed to #3
- 2026-11-27: 10 tickets published (#2–#11, native Gitea dependencies, `Part of #1`)
- 2026-11-27: Spec published (Gitea #1, `ready-for-agent`); research note committed; grilling Q26–Q30 settled

- 2026-11-27: Grilling done; GLOSSARY.md, ADR-0001 (test strategy), agent-skills setup committed
- 2026-11-27: 5 triage labels created in Gitea
- 2026-11-27: `git init`, remote `origin` → local Gitea `tools/simplesearch`, `main` pushed
