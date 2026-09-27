# Budget Tracker — Agent Instructions

## Read first

1. `docs/ACCEPTANCE.md` — what "done" means for v1.
2. `docs/SPEC.md` — the technical contract (routing, identity/dedupe, privacy, write behavior).
3. `docs/STATUS.md` — current verified state and known blockers.

Git history is reference only for prior ideas; current docs, code, and verified DEV evidence govern decisions.

## Project direction

Spreadsheet-bound Google Apps Script against `Budget Tracker DEV`. Git is the source of truth, synced to DEV via repository-local `clasp`. Production is a separate, explicitly approved cutover — never a default target. The AI workbook is generated from the main workbook; it is never an independent source of truth.

## Core rules

1. **DEV only** unless production is explicitly approved for a specific action.
2. **Fail closed.** Ambiguous routing, ambiguous mapping, identity conflicts, privacy violations, or an unsafe workbook shape stop that operation — never guess (see `docs/SPEC.md`).
3. **The local installation config is the source of truth for mappings.** Accounts, formats, columns, and default rules live in the git-ignored `config/installation.local.json`; `src/SourceRegistry.gs` is the generic loader. Don't duplicate installation data in docs, and never commit the local config or `src/GeneratedInstallationConfig.gs`.
4. **Follow the privacy contract** in `docs/SPEC.md` for workbook, logs, and git.
5. **Idempotency is mandatory.** Re-importing the same or an overlapping file must never create duplicate rows.
6. **Validate fully in memory before mutating.** Lock writes; back up before any destructive/structural mutation.
7. **Make the smallest change required.** Don't implement deferred features (health repair, AI generation, dashboards, remote autonomy, etc.) as a side effect of import work — see `docs/ACCEPTANCE.md` for what's actually in scope.
8. **Batch spreadsheet I/O.** No cell-by-cell loops.
9. **No Python. No external services** beyond Sheets/Drive/Apps Script built-ins.

## Workflow

Run the narrowest relevant tests while making a change; run `npm run check` before a completed change is pushed. When a change affects the import-affecting workflow, verify it against the actual DEV menu, not just tests (see `docs/ACCEPTANCE.md`).

After a completed, task-sized change: create a focused Conventional Commit and push to the current branch if an upstream is configured. Stage only files belonging to that task, and verify the privacy contract in `docs/SPEC.md` is met. Don't commit partial work, rewrite remote history, or force-push.
