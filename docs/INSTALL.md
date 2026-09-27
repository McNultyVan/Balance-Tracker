# Install Budget Tracker in a Google Sheet

Budget Tracker is installed as a separate Apps Script project bound to the spreadsheet you choose. The spreadsheet may be blank or may contain unrelated sheets. Budget Tracker manages only its own project sheets and enabled supported ledgers.

## Prerequisites

- Node.js 24 or newer and the repository-local dependencies installed with `npm ci`.
- A Google account with edit access to the target spreadsheet.
- The Apps Script API enabled for that Google account.
- The target spreadsheet must not be the configured DEV spreadsheet.

## Installation

1. Open the target Google spreadsheet, choose **Extensions → Apps Script**, and copy the Script ID from **Project Settings**.
2. Copy `config/installation.example.json` to `config/installation.local.json` and describe your accounts, source formats, and detection rules in it (see "Installation config" in `docs/SPEC.md`). Keep it uncommitted; the push scripts validate it and generate `src/GeneratedInstallationConfig.gs` from it.
3. Copy `.clasp.production.example.json` to `.clasp.production.json` and `.budget-tracker.production.example.json` to `.budget-tracker.production.json`. Enter the production Script ID, spreadsheet ID, clasp user, expected Google account, and the DEV IDs used only for separation checks. Keep both local files uncommitted.
4. Authorize the production clasp user with `npx clasp login --user budget-tracker-production --no-localhost`, complete the printed authorization flow, and confirm that it is the account named in the production configuration.
5. Recheck both local production configuration files, then run `npm run push:prod:manual`. Confirm that it reports `targetValidated: true`, `authorizedAccountValidated: true`, `UPLOAD_ONLY`, the uploaded file count, and `remoteExecutionVerified: false`.
6. Reload the spreadsheet and choose **Budget Tracker → Setup / Repair Configuration**. Review the read-only sheet/action preview and confirm Setup only when every listed target is correct. Confirmed Setup binds this script installation to the active spreadsheet and creates a pre-change backup before workbook changes.
7. To enable another supported account or rename its destination, edit only **Destination Tab** or **Enabled** in the Accounts table, then run **Setup / Repair Configuration** again and confirm its preview.

Setup fails closed for incompatible ledger headers, ambiguous aliases, formulas inside ledger bodies, duplicate destinations, reserved names, conflicting tables, or a workbook other than the bound installation.
