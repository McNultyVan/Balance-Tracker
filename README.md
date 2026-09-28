# Budget Tracker

Budget Tracker is a spreadsheet-bound Google Apps Script application. The Git repository is the source of truth; repository-local `clasp` can synchronize source to the protected DEV project or install it into a separate bound project for another Google spreadsheet.

The [`workbook/`](workbook/) directory contains a sanitized public workbook template exported from the starter layout. It is intentionally data-free; the Apps Script source remains in [`src/`](src/).

Supported imports are limited to the account formats registered in the installation's local config (`config/installation.local.json`, copied from `config/installation.example.json` and never committed); `src/SourceRegistry.gs` loads it generically. A blank spreadsheet or one containing unrelated sheets can be initialized with the bound-clasp procedure in [`docs/INSTALL.md`](docs/INSTALL.md).

Production installation uses separate ignored configuration and performs an upload only. The first confirmed Setup binds the active spreadsheet, provisions project storage, and manages only enabled supported ledgers; unrelated sheets remain outside project scope.

## Development and evaluation

The active implementation lives in `src/`, with Node tests in `tests/` and repository automation in `scripts/`.

```powershell
npm ci
copy config\installation.example.json config\installation.local.json  # then edit it
npm run check
npm run push:dev:manual
npm run test:integration
```

The upload-only manual command validates the DEV target/account, runs the local gate, generates the installation config and a build marker, checks the upload allowlist, and pushes without claiming remote execution. Compare its build ID in the DEV Apps Script editor.

One-time DEV authorization: enable the Apps Script API for the DEV Google account at <https://script.google.com/home/usersettings>, run `npx clasp login --user budget-tracker-dev --no-localhost`, complete the printed authorization URL, and confirm with `npx clasp --user budget-tracker-dev show-authorized-user`. Don't share the redirect address, authorization code, or token files.

The spreadsheet menu provides setup, dry-run analysis, approved import, workbook health audit, deterministic repair, an in-place **Run Privacy check** action, and report access. Project-owned ranges are managed as native Google Sheets tables through the Advanced Sheets service, so their formatting, filters, and table expansion remain available during manual workbook use. Follow `docs/ACCEPTANCE.md` for DEV acceptance.

`_Budget Tracker Duplicates` lists kept-overlap rows: incoming rows that share an identifier with an existing transaction but differ in some field. They were already written to their ledger; the table is an audit and review surface, not a quarantine, and editing it changes nothing. Exact duplicates are skipped and never appear there. Make any correction in the ledger itself.

The tracker separates the replace-on-run **Latest details** table from persistent **Import review cases**. Latest details identifies exact affected source or ledger rows whenever an error is row-specific and links to the persistent case key when applicable. Action history retains 100 runs; the audit log, resolved review cases, and kept-duplicate records retain 2,000 rows; open review cases are never pruned. The backup folder keeps the newest 10 matching backups when Drive permissions allow old files to be trashed.

## Routing configuration

**Setup / Repair Configuration** creates a titled, horizontal `_Budget Tracker Config` sheet. Each section has a title, a blank spacer row, and a native-table header. It separates logical financial accounts, supported source/export formats, and individual detection rules. The installation config names the logical destination workbook; each account's destination tab (for example `Sample Ledger`) is a sheet inside that workbook.

Routine edits can enable or disable registered accounts, formats, or rules and add one `ACCOUNT_LAST4` or `FILENAME_CONTAINS` rule per row. An account, format, and rule must all be enabled for that rule to apply. A last-four value can include a dash, such as `11-1`. Destination, format, Data Through, parsing, and identity fields are reference values from the installation config; validation rejects changes to them. Adding a new account entirely through Sheets is future scope.

Routing uses exact source structure first, account-last-four evidence from CSV account fields, identified memo account values, or filenames when structure is shared, and filename evidence as a fallback. Multiple plausible matches are rejected as `AMBIGUOUS_SOURCE`. One logical account may have several source formats that write to the same destination tab.

## Adding accounts: current boundary

The config sheet exposes account and source-format names, destinations, Data Through fields, identity-strategy descriptions, Enabled switches, and editable detection rules. The names, destinations, and strategy descriptions are validated against the installation config; changing their cells does not change the parser. A new sheet plus config rows alone cannot register a new account.

To add an account, add the account, its source format (CSV header signature and aliases, source-to-ledger field mapping, identity fields, freshness field, prohibited fields), and its detection rules to your local installation config; add a synthetic fixture and test for any new parsing behavior. Then run `npm run push:dev` and DEV Setup, which makes a pre-change backup. New parsing, identity, or privacy behavior still needs a code change. Making this entire process editable in Sheets is future scope; it needs a validated mapping schema and migration design before the importer can trust workbook-only definitions.

## Historical implementation

The retired Python CLI, tests, configuration, and historical Markdown have been removed. Git history remains the reference if an earlier idea must be reviewed; no Python code is part of active development or acceptance testing.

`data/incoming/` remains git-ignored. Follow the privacy contract in `docs/SPEC.md` when committing.
