# Budget Tracker — Status

_Updated: 2026-09-27. Branch `Production-Version`._

This is a short current-state summary. The earlier chronological log was retired; Git history holds it.

## Current state (local)

- `npm run check` passes: lint, 210 tests, manifest, and privacy.
- **Installation data is local.** Accounts, source formats, and default detection rules live in the git-ignored `config/installation.local.json`. The push scripts validate it and generate the git-ignored `src/GeneratedInstallationConfig.gs`, which clasp uploads. `src/SourceRegistry.gs` is a generic loader. Tests use the synthetic `tests/fixtures/installation.test.json`. See "Installation config" in `docs/SPEC.md`.
- **Backups** are created, not verified. `Backup.create` copies the workbook and no longer reopens or hashes the copy. A failed copy is `BACKUP_CREATE_FAILED` and no workbook change is made. The report says "Pre-change backup created" and warns when old backups were not pruned.
- **Import executes the stored analysis.** Analyze stores a compact, build-bound approved plan in Script Properties (see `docs/SPEC.md`). Import loads it, checks each approved file's bytes and each analyzed ledger's structure and data edge, and writes the approved rows without planning or reconciling again. A changed file is `IMPORT_APPROVAL_STALE_FILE` and stays in the Inbox, and if it had planned rows, later files for its ledger are `DEPENDENT_FILE_BLOCKED` (their analysis assumed its rows); a changed ledger is `IMPORT_APPROVAL_STALE_TARGET` and blocks only its files. With no plan, Import fails `IMPORT_APPROVAL_MISSING`; with a damaged one, `IMPORT_APPROVAL_INVALID`; with one from another build, `IMPORT_APPROVAL_STALE`.
- **Same-ledger files.** Several READY files for one ledger now append in sequence in one Import; previously a later file overwrote an earlier file's rows.
- **Analyze runtime.** Analyze parses each CSV once, fetches table metadata once, inspects each ledger and format once, rebuilds each ledger's historical identity once without audit hashing (digest calls across the fixture regression set fell from 1,260 to 448), and finds reconciliation candidates through an index. It validates only the ledgers the Inbox files target. Review cases are written in one pass.
- **Timing.** Analyze and Import each log one `BT_PERF` line with phase durations and counts only.
- **Four-column wallet export** (the account the synthetic `wallet_4`/`wallet_15` formats stand in for). It no longer requires a `Description` ledger column: its description is now the counterparty field, written to the existing `Name` column (a change to the local installation config). When a row is strong under both of that account's formats, the wider 15-column identity keeps scoring it, so historical rows keep their identity. An in-memory check of the real local config against the supplied workbook passed: every four-column CSV routes to that account's ledger, all historical rows keep their 15-column identity, and re-importing a file is all duplicates.
- **Header Aliases.** Config has a fifth table, `[Header Aliases]` at `Y`. Use it when a provider renames a column but the data means the same thing. It changes header recognition only, never mapping, identity, or ledger columns (see `docs/SPEC.md`, Routing).
- **Card routing.** Four `ACCOUNT_LAST4` rules for the identical-header card exports are in the local installation config. A local check against it routes each card export to its own format by its last four, and an unknown last four stays `AMBIGUOUS_SOURCE`.

## Required manual steps

1. On each machine that pushes, create `config/installation.local.json` (copy `config/installation.example.json`, or restore the private copy) before `npm run push:dev`. The push stops without it.
2. Existing workbooks do not gain new default rules automatically. Add the four card `ACCOUNT_LAST4` rows by hand in `_Budget Tracker Config` → Detection Rules on DEV (and later on production): Source Format ID, `ACCOUNT_LAST4`, the last four, `TRUE`.
3. After pushing this build, rerun Analyze before Import: an analysis stored by an earlier build is not accepted.
4. On each machine that pushes, update the four-column wallet format in `config/installation.local.json` as described above (the private copy on this machine is already updated).
5. After pushing, run Setup before Analyze. It adds the Header Aliases table, resizes the Column Guide, and reorders `_Budget Tracker Duplicates` so `counterparty` follows `transaction_id`. The reorder migrates existing rows by header name, behind the usual pre-change backup. Until Setup runs, an Import that records a kept duplicate fails closed with `DUPLICATE_TABLE_SCHEMA_MISMATCH`.

## Known limitation: four-column wallet history

The four-column export is the provider's credit-line view, not the 15-column account view under new headers. Its IDs never appear in the 15-column `Transaction ID` column, its descriptions are card-statement descriptors, and purchases carry the opposite sign. Its rows therefore never dedupe against 15-column history. Import only four-column rows dated after the ledger's current Data Through; remove any rows on or before that date, which duplicate existing ledger rows, before importing.

## Verified on DEV

The owner ran the build before the stale-file dependency fix through the actual DEV menu (reported 2026-09-27). Setup, Privacy Check, Workbook Health Audit, Analyze Import Inbox, and Import Valid Inbox Files all work as expected on the basic cases, and are somewhat slow but acceptable. No `BT_PERF` values were recorded.

The stale-file dependency fix (a blocked earlier file blocks later files for the same ledger) is covered by local tests only and takes effect after the next `npm run push:dev`. Rerun Analyze after pushing.

The four-column wallet fix and Header Aliases are covered by local tests and the in-memory real-data check only; they still need the DEV menu run (Setup twice, then Analyze and Import a four-column file dated after the ledger's Data Through, then Analyze it again).

The code is frozen for this phase. Start another optimization pass only if recorded `BT_PERF` timings show a specific bottleneck.

Production is a separate, explicitly approved cutover: `push:prod:manual`, then one controlled import, then confirm the backup exists and only ledger rows changed.
