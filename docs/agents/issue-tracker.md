# Issue tracker: Gitea

Issues and specs for this repo live as issues in the local containerized Gitea (`http://localhost:3000/tools/simplesearch`). Use the `tea` CLI for all operations.

Run `tea` inside this clone: it picks the `localhost` login and the `tools/simplesearch` repo from `git remote`. Outside the clone, add `--login localhost --repo tools/simplesearch`.

## Conventions

- **Create an issue**: `tea issues create --title "..." --description "..."`. For multi-line bodies, use `--description-file -` with a heredoc. Add `--labels a,b` to label it at creation.
- **Read an issue**: `tea issues <index> --comments`.
- **List issues**: `tea issues ls --state open --output json --fields index,title,body,labels,comments`, plus `--labels` / `--state` filters as needed.
- **Parent / child**: Gitea has no sub-issues. Put `Part of #<parent>` at the top of the child body, and add the child to a task list (`- [ ] #<child>`) in the parent body.
- **Comment on an issue**: `tea comment <index> "..."`
- **Apply / remove labels**: `tea issues edit <index> --add-labels "..."` / `--remove-labels "..."`
- **Close**: comment first (`tea comment <index> "..."`), then `tea issues close <index>`.
- **Raw API** (for anything `tea` lacks): `tea api [-X METHOD] [-f key=value] /repos/{owner}/{repo}/...`

## Pull requests as a triage surface

**PRs as a request surface: no.** _(Set to `yes` if this repo treats external PRs as feature requests; `/triage` reads this flag.)_

When set to `yes`, PRs run through the same labels and states as issues: `tea pulls <index>` / `tea pulls ls`, `tea comment <index>`, `tea issues edit <index> --add-labels` (PRs share the issue index space), `tea pulls close <index>`.

## When a skill says "publish to the issue tracker"

Create a Gitea issue.

## When a skill says "fetch the relevant ticket"

Read it as in **Read an issue** above.

## Wayfinding operations

Used by `/wayfinder`. The **map** is a single issue with **child** issues as tickets.

- **Map**: a single issue labelled `wayfinder:map`, holding the Notes / Decisions-so-far / Fog body. `tea issues create --labels wayfinder:map ...`.
- **Child ticket**: an issue with `Part of #<map>` at the top of its body, listed in the map's task list. Labels: `wayfinder:<type>` (`research`/`prototype`/`grilling`/`task`). Once claimed, the ticket is assigned to the driving dev.
- **Blocking**: Gitea's native issue dependencies. Add an edge with `tea api -X POST /repos/tools/simplesearch/issues/<child>/dependencies -f owner=tools -f repo=simplesearch -F index=<blocker>`. List a ticket's blockers with `tea api /repos/tools/simplesearch/issues/<child>/dependencies`. If dependencies are disabled, use a `Blocked by: #<n>, #<n>` line at the top of the child body instead. A ticket is unblocked when every blocker is closed.
- **Frontier query**: list the map's open children (from its task list), drop any with an open blocker or an assignee; first in map order wins.
- **Claim**: `tea issues edit <n> --add-assignees carl`, the session's first write.
- **Resolve**: `tea comment <n> "<answer>"`, then `tea issues close <n>`, then append a context pointer (gist + link) to the map's Decisions-so-far.
