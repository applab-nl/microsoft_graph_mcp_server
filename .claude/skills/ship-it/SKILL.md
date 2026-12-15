---
name: ship-it
description: Ship work on microsoft-graph-mcp-server — commit on a feature branch, run the offline test gate and a stdio smoke test of the MCP server (there is no CI), check version and docs sync, push, open a PR on applab-nl/microsoft_graph_mcp_server, merge with a regular merge commit, clean up, and report outdated dependencies. Use whenever the user says "ship it", "/ship-it", "wrap up the session", "close out", "let's land this", "we're done — push and PR", or otherwise wants the full close-out flow rather than a single step.
---

<!--
generated-by: install-ship-it
generated-from: ship-it@1.3.0
generated-on: 2026-12-15
steps: [local-gate, smoke-stdio, version-sync, docs-sync, dependency-refresh]
-->

# Ship It — microsoft-graph-mcp-server

Takes work from "code is done" to "merged and cleaned up" without further prompting. Pause only when something needs a human decision.

This repo has **no CI and no required reviewers**: the local gate (steps 1a–1b) is the only check before merging, so never skip it.

## Never run the full test suite

`pytest` with no paths hits the signed-in Microsoft 365 account: `tests/email/test_move_all_emails_safe.py` and `tests/general/test_performance.py` create mail folders and messages in the real Inbox, and `tests/general/test_user_settings.py` overwrites the project `.env`. Only run the files listed in step 1a.

## Preconditions

- In a git repo, and `gh auth status` succeeds.
- The active `gh` account can push: `gh repo view --json viewerPermission -q .viewerPermission` is `WRITE`, `MAINTAIN` or `ADMIN`. If not, stop and tell the user to switch (`gh auth switch --user <account>`). Don't push with another account's token on your own.
- **On `main`** with uncommitted work (history shows work often starts there): create a branch first, `git switch -c <type>/<short-name>` (e.g. `fix/mcp-v2-port`), and carry the changes over. Commits already on local `main` but not on `origin/main`: stop and ask whether to move them to a branch.

### Re-entry guard

Run first on every invocation: `gh pr view --json number,state,mergedAt,url`.

- **`MERGED`** → go to [Step 6 cleanup](#step-6--merge-and-clean-up). If cleanup is done too, print `result: PR #N was already merged; nothing left to do` and stop.
- **`CLOSED`** → report and stop.
- **`OPEN`** → continue at the step matching the current state.

## Step 1 — Gate, then commit

Changed paths: `git diff origin/main...HEAD --name-only` plus `git status --short`.

### 1a. Offline test gate (always)

```bash
uv run --with pytest --with pytest-asyncio pytest -q -p no:cacheprovider \
  tests/validation/test_validation.py tests/auth/test_token_manager.py \
  tests/clients/test_base_client_timezone.py tests/teams/test_teams_chats.py \
  tests/general/test_dispatch_table.py
```

Pass = all green. On failure, fix and rerun before committing.

Informational: `tests/calendar/test_respond_to_event.py` and `tests/calendar/test_manage_my_event.py` are offline but have 13 failures that predate 2026-12-15. Run them with `-rf`. They don't block unless a test fails that also passes on `origin/main` (check in a throwaway worktree: `git worktree add <scratch>/base origin/main`, `uv sync`, rerun, `git worktree remove`).

### 1b. Stdio smoke test

Runs when changed paths match `microsoft_graph_mcp_server/server.py`, `microsoft_graph_mcp_server/tools/**`, `microsoft_graph_mcp_server/handlers/**`, `pyproject.toml` or `uv.lock`.

```bash
uv run python .claude/skills/ship-it/smoke_stdio.py
```

Pass = a `PASS:` line and exit 0 (initialize, tools/list, and a bad-argument `tools/call` rejected with an input-validation error). No Graph calls are made.

### 1c. Version sync

Runs when changed paths match `pyproject.toml`, `setup.py`, `microsoft_graph_mcp_server/__init__.py` or `microsoft_graph_mcp_server/config.py` **and** a version string changed. The version must be identical in all four:

```bash
grep -nE '^version|version=|__version__|server_version' pyproject.toml setup.py \
  microsoft_graph_mcp_server/__init__.py microsoft_graph_mcp_server/config.py
```

Mismatch → fix before committing.

### 1d. Docs sync

Runs when changed paths match `microsoft_graph_mcp_server/tools/**` or `microsoft_graph_mcp_server/handlers/**` and a tool, action or argument was added, renamed or removed. Update `README.md` and the matching file in `doc/` (e.g. `doc/EMAIL_FUNCTIONS.md`, `doc/CALENDAR.md`) so they describe the new behaviour. Internal-only changes skip this in one line.

A docs-only branch skips 1b–1d and says so in one line.

### 1e. Commit

- Stage specific paths from `git status --short` — **never** `git add -A` / `git add .`. Never stage `.env` or `*.log` files.
- Message: `emoji type(scope): subject` (✨feat, 🐛fix, ♻️refactor, ✅test, 📝docs, 🔧chore, ⚡perf, 👷ci) with a body explaining why, via HEREDOC.
- No `--amend`, no `--no-verify`. A failing hook means fix and make a new commit.

## Step 2 — Push

`git push -u origin HEAD`. Rejected (non-fast-forward or 403) → stop and report. Never force-push.

## Step 3 — Create PR

Skip if `gh pr view` already shows one. Otherwise `gh pr create --base main` with a title under 70 chars and a HEREDOC body:

```markdown
## Summary
- <what changed and why>

## Test plan
- [x] Offline test gate (step 1a)
- [x] <smoke / version / docs steps that ran, or "skipped: <reason>">
```

Mention once that the user can run `/ultrareview` themselves for an AI review.

## Step 4 — Monitor

No CI and no review bot wait. Check once:

```bash
gh pr view <number> --json mergeable,mergeStateStatus,reviews,comments
```

Report any review comments that are already there.

## Step 5 — Triage blockers

- Comment or review explicitly tagged critical/high → fix, back to Step 1.
- `mergeStateStatus: DIRTY` (conflict) → surface to the user; don't auto-resolve.
- Unsure about severity → ask with `AskUserQuestion`.
- Everything else (nits, untagged suggestions) → report, don't fix.

## Step 6 — Merge and clean up

Proceed when the gate passed, `mergeable` is `MERGEABLE` and there's no blocker:

```bash
gh pr merge <number> --merge --delete-branch
```

If a permission check refuses the merge, ask the user once with `AskUserQuestion`. Don't retry another way.

### Cleanup

Confirm `gh pr view <number> --json state` is `MERGED` before deleting anything.

```bash
WT=$(git rev-parse --show-toplevel)
ROOT=$(git worktree list --porcelain | head -1 | sed 's/^worktree //')
BRANCH=$(git branch --show-current)
```

- **Linked worktree** (`$WT` ≠ `$ROOT`): `git -C "$WT" status --porcelain` must be empty (ignored files aside), else stop. If this session used `EnterWorktree`, call `ExitWorktree` with `remove`. Otherwise use `phantom delete <name>` (if phantom lists it), or `git -C "$ROOT" worktree remove "$WT"` without `--force`. Then `git -C "$ROOT" branch -D "$BRANCH"` and `git -C "$ROOT" fetch origin --prune`. Use `git -C "$ROOT" pull --ff-only` only if the primary checkout is on a clean `main`.
- **Primary checkout**: `git switch main && git pull --ff-only && git branch -D "$BRANCH"`.
- Leftover merged branches or orphaned worktrees: list them in one line and offer removal. Don't delete them unasked.

## Step 7 — Dependency refresh report

```bash
uv lock --upgrade --dry-run
```

Report the outdated packages in a few lines, flagging major-version jumps (e.g. `mcp 2 → 3`). Don't apply them; upgrading is a separate branch the user starts.

## Final report

End with one line:

```
result: Merged PR #N (<title>); gate <pass>, smoke <pass|skipped>; branch cleaned up; <k> deps outdated
```
