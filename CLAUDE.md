# simplesearch

## Agent skills

### Issue tracker

Issues live in local Gitea (`tools/simplesearch` at localhost:3000), managed with the `tea` CLI. See `docs/agents/issue-tracker.md`.

### Triage labels

Default five canonical labels (`needs-triage`, `needs-info`, `ready-for-agent`, `ready-for-human`, `wontfix`). See `docs/agents/triage-labels.md`.

### Domain docs

Single-context: one root `GLOSSARY.md` + `docs/adr/`. See `docs/agents/domain.md`.

## Working on tickets

- Tick off each acceptance-criteria checkbox (`- [ ]` → `- [x]`) in the ticket's Gitea issue body as soon as it is done, not in a batch at the end. Edit the body with `tea issues edit <n> --description-file -`, keeping the rest of the body unchanged.
- Close a ticket only when every box is ticked; comment what was done first (see `docs/agents/issue-tracker.md`).
