# Install Budget Tracker in a Google Sheet

Budget Tracker is installed as a separate Apps Script project bound to the spreadsheet you choose. The spreadsheet may be blank or may contain unrelated sheets. Budget Tracker manages only its own project sheets and enabled supported ledgers.

## Prerequisites

- Node.js 24 or newer and the repository-local dependencies installed with `npm ci`.
- A Google account with edit access to the target spreadsheet.
- The Apps Script API enabled for that Google account.
- The target spreadsheet must not be the configured DEV spreadsheet.

## Installation

Use these steps for the first installation on an approved production workbook.

1. Open the target Google spreadsheet, choose **Extensions → Apps Script**, and copy the Script ID from **Project Settings**.
2. Copy `config/installation.example.json` to `config/installation.local.json` and describe your accounts, source formats, and detection rules in it (see "Installation config" in `docs/SPEC.md`). Keep it uncommitted; the push scripts validate it and generate `src/GeneratedInstallationConfig.gs` from it.
3. Copy `.clasp.production.example.json` to `.clasp.production.json` and `.budget-tracker.production.example.json` to `.budget-tracker.production.json`. Enter the production Script ID, spreadsheet ID, clasp user, expected Google account, and the DEV IDs used only for separation checks. Keep both local files uncommitted.
4. Authorize the production clasp user with `npx clasp login --user budget-tracker-production --no-localhost`, complete the printed authorization flow, and confirm that it is the account named in the production configuration.
5. Recheck both local production configuration files, then run `npm run push:prod:manual`. Confirm that it reports `targetValidated: true`, `authorizedAccountValidated: true`, `UPLOAD_ONLY`, the uploaded file count, and `remoteExecutionVerified: false`.
6. Reload the spreadsheet and choose **Budget Tracker → Setup / Repair Configuration**. Review the read-only sheet/action preview and confirm Setup only when every listed target is correct. Confirmed Setup binds this script installation to the active spreadsheet and creates a pre-change backup before workbook changes.
7. To enable a registered account, follow the workbook steps below. Use the DEV workbook to qualify a new account before any separately approved production rollout.

## Register a card in an existing workbook

1. Gather the intended destination tab name, the CSV header row, and the existing ledger's table headers if it already has data. Establish what each exported field means, including date and amount conventions and which fields reliably identify one transaction across exports. For matching card exports, confirm the last four characters of the card identifier and where the importer can find them. Use synthetic values to illustrate row shapes and keep the actual export in private storage. Keep full account or routing numbers, credentials, and transaction rows out of the repository, config, filenames, and shared diagnostics. If the mapping, identity, or routing evidence is unclear, resolve it before registering the card.
2. Edit the existing ignored `config/installation.local.json`. Preserve its other entries. Use `config/installation.example.json` for structure and the installation config section of [the spec](SPEC.md#installation-config) for field definitions.
   - Add an **accounts** entry with a unique stable `accountId` and the intended `destinationTab`. If you set `stableLedgerKey`, keep it fixed through tab renames.
   - Add a unique **sourceFormats** entry linked to that account. Set the verified `acceptedHeaders` and `mapping`, the date field for Data Through, and the supported parsing, identity, payload, and privacy settings. Use `destinationHeaders` where needed to match the existing ledger. Use strong or medium identifiers only when the export supports them and define the weak comparison fields from the verified data. For an already registered card with a new export format, add the format under its existing account.
   - Add an enabled **detectionRules** entry linked to the source format. For cards with identical headers, use `ACCOUNT_LAST4` and the verified last four characters as a string, preserving leading zeros and any dash in those four characters. The importer can use evidence from account fields, recognized account values in memos, or the filename. A configured `FILENAME_CONTAINS` rule can use a consistent, distinctive, non-sensitive filename token. Confirm the evidence uniquely identifies this card among matching formats.
3. Review the mappings and detection evidence, then upload to the configured DEV project with `npm run push:dev:manual`. The upload command validates and generates the installation config. For a separately approved production update, use the same verified production target and upload command from the first-installation procedure. Keep the local config and generated source out of Git. Source upload and workbook Setup are separate operations.
4. Reload the workbook and run **Budget Tracker → Setup / Repair Configuration**. On production, review and confirm the preview. Configured DEV applies Setup directly. In `_Budget Tracker Config`, locate the registered card in **Accounts**. Set **Destination Tab** to the intended tab and **Enabled** to `TRUE` if needed. Leave the account ID and destination workbook as generated. Run Setup again after enabling the account or changing its destination. Setup creates the missing ledger tab for an enabled account or adopts an eligible existing one.
5. For a populated destination, check that a native Google Sheets table starts at its header and contains its ledger data, with matching headers and a blank boundary immediately below and to the right. Setup adopts a compatible populated table as-is. If Setup reports `LEGACY_FILTER_PRESENT`, remove the old-style filter and ensure the intended ledger range is a native table. If it reports `NATIVE_TABLE_REQUIRED`, convert the ledger range to a native table. Resolve any adjacent content, ambiguous headers, or competing sheet names before retrying. Use **Open Import / Health Report** to check the card's result even when Setup completes for other accounts.
6. In the existing workbook's **Detection Rules** table, add the new rule if it is missing. An existing table keeps its workbook rules and does not receive new defaults from the upload. Enter **Source Format ID**, **Evidence Type**, **Evidence Value**, and **Enabled** in one row, using the registered format ID, the chosen evidence type, the verified evidence, and `TRUE`. Enter an account suffix as plain text to preserve leading zeros. Check that no conflicting enabled rule or obsolete filename token points the same evidence at a different matching format.

## Import a Drive CSV

1. In the intended workbook, open **Budget Tracker → Open Import / Health Report** and follow its Inbox folder link to **Financial Import Inbox**. After Setup creates or adopts the card ledger and its detection rules are in place, put one representative UTF-8 CSV directly in that folder for the first card check. Keep the `.csv` extension and any verified routing token. Check which other files are in the Inbox before analyzing, because the menu plans all CSVs there.
2. Run **Budget Tracker → Analyze Import Inbox** and open the report. In **Latest details**, confirm the file is ready, the destination tab identifies the intended card, and the new, duplicate and kept-overlap counts match expectations. Analyze updates the tracker and saves the import plan while leaving ledger data and files in place. If the route is wrong, ambiguous, or rejected, correct the evidence or the reported problem and analyze again before confirming any import.
3. Run **Budget Tracker → Import Valid Inbox Files** and confirm. Import carries out the saved analysis. Analyze again after any file, routing, or workbook change or a new source upload. Files added after Analyze wait for the next run. If Import reports a stale or blocked file, review the reason and rerun Analyze after resolving it.
4. Open the report again. Check the expected rows in the intended ledger, any retained overlaps in `_Budget Tracker Duplicates`, and successful files in **Financial Import Processed**. Rejected files go to **Financial Import Rejected** when Import processes them. Check the report and the Inbox for files left pending or blocked.

## Manual verification

- Run Setup again and confirm that the card remains enabled at the same ledger and that a clean repeat needs no repair.
- Import the representative CSV and compare the ledger and kept-duplicate row counts to the approved analysis. Check that other ledgers and unrelated sheets stayed unchanged.
- For an import that wrote rows, follow the report's **Recovery** link to the pre-change copy in **Budget Tracker Backups**. Open it and verify that the intended ledger is present in its pre-import state. The app reports creation of the copy. The operator verifies its contents.
- Upload a second copy of the exact same CSV bytes as a new Drive file, keeping any necessary filename evidence. Analyze again and confirm zero new rows and zero kept overlaps. Import it and confirm that the ledger and kept-duplicate row counts are unchanged and the copy moved to Processed. Import creates a backup only when there are ledger rows to write.
- For full DEV acceptance, also exercise an overlapping export with a new row and a differing transaction under an unambiguous identifier. Verify exact matches are skipped, the differing row is preserved and recorded, and the privacy and backup checks in [Acceptance](ACCEPTANCE.md#the-6-acceptance-tests) pass.
