# Budget Tracker — v1 Acceptance (authoritative)

> This document is the single authoritative definition of "Budget Tracker v1 complete." See `docs/SPEC.md` for the technical contract this acceptance target assumes, and `docs/STATUS.md` for current progress against it. Earlier phase/outcome documents that predate this one are gone; their substance lives here, in `docs/SPEC.md`, or in Git history.

## Why this exists

Source code implements import, identity comparison, a workbook health audit, and an in-place privacy check (see `docs/STATUS.md`). DEV execution evidence is tracked separately from local tests and source upload.

## v1 acceptance statement

On the DEV workbook, a supported CSV placed in the Inbox can be analyzed and imported into its correct ledger. Repeating identical content adds zero rows. An overlapping export skips normalized exact matches and retains differing rows with the same logical identifier in both the ledger and persistent duplicate table. The privacy contract in `docs/SPEC.md` holds. A recoverable backup exists before any real write. Failed files remain clearly identifiable. Protected/non-target sheets are unchanged.

## Core v1 workflow

Only these menu operations are required to be proven for v1:

1. **Setup** — provision/validate the DEV workbook and routing config.
2. **Analyze Inbox** — show what would import, to which ledger, and how many new/duplicate/conflicting rows; update tracker state without writing ledger rows or moving files.
3. **Import Inbox** — mutate: carry out the last analysis, after checking that its files and destination ledgers have not changed since, with a backup checkpoint.
4. **View last result** — show the outcome of the last operation.

Workbook health audit, privacy check, review-case dashboards, and remote execution entry points have separate status in `docs/STATUS.md`.

The project-owned tracker/config/duplicate ranges are native Google Sheets tables after Setup, except the hidden Audit log, which is plain sheet content. If Google rejects a native-table call, Setup still completes with the correct plain range, reports `NATIVE_TABLE_SKIPPED`, and retries on the next run. On the live workbook, `_Budget Tracker Duplicates` must end up with a native `Kept duplicate candidates` table at `A3:AQ4` (seven native project tables in all) and a second Setup must make no native-table attempt. Latest details is per-run and replaceable; Import review cases is persistent and has no overlapping role. History retention is 100 runs, data/log retention is 2,000 rows without pruning open review cases, and backup retention is the newest 10 matching backup files.

## The 6 acceptance tests

v1 is accepted for a given ledger account only when all six pass on the live DEV workbook:

1. **Setup is idempotent** — running Setup twice produces no unwanted changes the second time.
2. **Import one new file** — a supported CSV analyzes and imports cleanly into its correct ledger tab.
3. **Repeat the same file** — re-importing identical content adds zero new rows.
4. **Overlapping file** — a file that partially overlaps a previous import skips normalized exact rows and adds new or differing rows.
5. **Differing duplicate candidate** — an incoming row with the same unambiguous logical identifier but differing shared data is kept alongside the existing row and recorded on `_Budget Tracker Duplicates`; an exact match is skipped even across exports. An identifier already shared by distinct transactions never links a new one to them, and repeated identical weak transactions are matched one occurrence at a time, including across files in one analysis.
6. **Backup / privacy / non-target-sheet check** — a backup exists before the write, the privacy contract holds, and sheets outside the target ledger are unchanged.

## Sequencing rule

Prove one ledger account fully (all 6 tests) before bringing a second account into scope. Do not attempt to validate multiple accounts in parallel.

The Phase 1 accounts are the accounts registered in the installation config (see `docs/SPEC.md`). If a supported account has no representative export available to test with yet, it is marked **"implemented but unaccepted"** rather than blocking v1 — v1 does not require every registered account to be accepted, only that the workflow itself is proven on at least one, with the rest following the same sequence afterward.

## Non-goals for v1

The following are deferred: comprehensive historical duplicate cleanup, zero-code registration of new accounts/source formats, remote/autonomous Apps Script execution, and support for every legacy configuration/log schema indefinitely.

## Bound-clasp installation acceptance

The reusable installation is accepted when local synthetic verification establishes that DEV and production targets cannot overlap; an unconfigured production build can preview a blank or populated spreadsheet without writes; invalid, cancelled, ambiguous, or backup-failed Setup performs no workbook mutation; confirmed Setup binds only the active spreadsheet; enabled ledgers use canonical account-specific schemas and native tables; destination renames preserve identity; ledger sheets whose names differ from the registry only by case, spaces, underscores, or hyphens are adopted under their actual names without replacement sheets, while two equivalent names fail closed; disabled and unrelated sheets remain unchanged by Setup and Import; and repeat Setup is idempotent.

Privacy check is accepted when it repairs enabled-ledger exposures automatically, finds account numbers on other sheets such as a holdings sheet, summarizes them per sheet column without echoing an original value, leaves them unchanged and pending when declined, changes exactly the summarized cells after one pre-change backup when approved, and makes no backup on a clean rerun.

Local source checks and source upload are not live workbook execution. Production runtime remains unverified until explicitly authorized and observed separately. The operator installation procedure is maintained in `docs/INSTALL.md` and ends after confirmed Setup.
