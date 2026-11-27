# Status

| Item | Waiting on | Since | Next | Tickets |
|------|-----------|-------|------|---------|
| Walker, -Include, skipped items | user | 2026-11-27 | Build bundle (tests/README.md), run on Windows 5.1, paste report; close #4 if Windows cases pass (long-path note says hit vs skipped) | #4 |
| v1 implementation | agent | 2026-11-27 | Pick next of #5–#6 (can start before #4's Windows run) | #5–#6 |
| Real Word sample cases | queue | 2026-11-27 | Samples in `tests/fixtures/real/` (gitignored); local cases file | #9 |
| v1 Windows acceptance + tag | queue | 2026-11-27 | User runs full bundle on Windows 5.1 | #11 |

## Done recently

- 2026-11-27: #4 built (own walker, -Include, skipped items, args parsed by hand per ADR-0002, dir links reported as skipped); Docker 28 pass / 6 Windows-only not run
- 2026-11-27: #3 closed: first 5.1 round 15/15 PASS (Server 2019, sv-SE, OEM 850, RemoteSigned)
- 2026-11-27: #2 tracer bullet closed (tool + Docker self-test loop, 14 cases pass); Windows notes handed to #3
- 2026-11-27: 10 tickets published (#2–#11, native Gitea dependencies, `Part of #1`)
- 2026-11-27: Spec published (Gitea #1, `ready-for-agent`); research note committed; grilling Q26–Q30 settled

- 2026-11-27: Grilling done; GLOSSARY.md, ADR-0001 (test strategy), agent-skills setup committed
- 2026-11-27: 5 triage labels created in Gitea
- 2026-11-27: `git init`, remote `origin` → local Gitea `tools/simplesearch`, `main` pushed
