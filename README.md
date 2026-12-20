# Budget Tracker

Budget Tracker is a spreadsheet-bound Google Apps Script application. The Git repository is the source of truth; repository-local `clasp` can synchronize source to the protected DEV project or install it into a separate bound project for another Google spreadsheet.

The [`workbook/`](workbook/) directory contains a sanitized public workbook template exported from the starter layout. It is intentionally data-free; the Apps Script source remains in [`src/`](src/).

[Install Budget Tracker](docs/INSTALL.md) is the operator guide for installing and configuring a separate bound project. Source upload and workbook Setup are separate steps. The first confirmed Setup binds the active spreadsheet, provisions project storage, and adopts recognizable registered ledgers. Missing accounts start disabled, including on a blank spreadsheet. Setup and Import leave unrelated sheets unchanged.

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

**Setup / Repair Configuration** creates `_Budget Tracker Config` with tables for accounts, source formats, detection rules, the column guide, and header aliases. **Destination Workbook** is a fixed label from the installation config. **Destination Tab** is the editable name of the ledger sheet inside the bound spreadsheet. For a separate bound installation, edit **Destination Tab** or **Enabled** in Accounts, then run Setup again and confirm its preview. Setup can create a missing ledger when its registered account is enabled and can reconcile a supported sheet rename.

Routine edits can enable or disable registered accounts, formats, or rules and add one `ACCOUNT_LAST4` or `FILENAME_CONTAINS` rule per row. An account, format, and rule must all be enabled for that rule to apply. A last-four value can include a dash, such as `11-1`. Header aliases let a registered format recognize renamed CSV headers with the same meaning. Account IDs, format definitions, Data Through fields, mappings, and identity strategy come from the installation config.

Routing uses exact source structure first, account-last-four evidence from CSV account fields, identified memo account values, or filenames when structure is shared, and filename evidence as a fallback. Multiple plausible matches are rejected as `AMBIGUOUS_SOURCE`. One logical account may have several source formats that write to the same destination tab.

## Registering a new account

Register a new account and its source formats in the git-ignored `config/installation.local.json`, using `config/installation.example.json` as a model. The local config defines the export structure, ledger mapping, identity and freshness fields, privacy exclusions, and default detection rules. New parsing, identity, or privacy behavior requires a code change and synthetic test coverage.

Upload the updated source and generated config to the intended project, then run **Setup / Repair Configuration** there. For DEV, use the development workflow above. For a separate bound installation, follow the [operator guide](docs/INSTALL.md) for upload and confirmed Setup, then enable the account and apply Setup again if it starts disabled. Check the Detection Rules table for any required new rules because Setup preserves the existing rule table.

## Historical implementation

The retired Python CLI, tests, configuration, and historical Markdown have been removed. Git history remains the reference if an earlier idea must be reviewed; no Python code is part of active development or acceptance testing.

`data/incoming/` remains git-ignored. Follow the privacy contract in `docs/SPEC.md` when committing.
