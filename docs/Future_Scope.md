# Budget Tracker — Public Release Readiness Review

> Current direction update (2026-09-26): bound-clasp installation into an independently selected spreadsheet is now implemented in the `Production-Version` work. The template and Marketplace-style one-click distribution proposals below remain future options; statements that fixed-workbook runtime and arbitrary bound deployment are wholly unimplemented are superseded by the current technical spec and installation guide.

**Repository:** the original private Budget Tracker repository
**Review date:** September 23, 2026
**Current visibility:** Private
**Objective:** Create a separate, publicly available version that other people can install and use to manage their own financial transactions.

## Executive Summary

I inspected the current repository structure, implementation, configuration, documentation, deployment scripts, test fixtures, and recorded acceptance status.

**The existing project provides a foundation for a public tool, but it is currently designed around your personal financial workbook rather than around independent users.**

It is not necessary to rewrite the application. The core CSV importer, account detection, transaction deduplication, privacy handling, backup system, and reporting infrastructure could be reused.

The substantial work is concentrated in five areas:

1. Separating your personal configuration and workbook assumptions from the application.
2. Making it possible for a new user to install the application without modifying source code.
3. Providing a blank, compatible Google Sheets workbook.
4. Simplifying the deployment and initial configuration process.
5. Establishing a clean, privacy-reviewed public repository.

My recommendation is to preserve your existing private repository as your personal implementation and create a separate public repository with independent configuration, documentation, and releases.

The public version should initially remain a **Google Sheets and Google Apps Script CSV importer**, not become a complete financial management application.

---

# 1. Current Repository Assessment

## What already exists

The repository contains an Apps Script application with the following architecture:

| Component                 | Current implementation             | Public release implications              |
| ------------------------- | ---------------------------------- | ---------------------------------------- |
| CSV parsing               | `CsvParser.gs`                     | Reusable                                 |
| Institution adapters      | `Adapters.gs`, `SourceRegistry.gs` | Reusable with configuration changes      |
| Account detection         | `SourceRegistry.gs`                | Reusable                                 |
| Transaction identity      | `Identity.gs`                      | Reusable                                 |
| Duplicate handling        | `LedgerWriter.gs`, `Review.gs`     | Reusable                                 |
| Import orchestration      | `ImportController.gs`              | Reusable                                 |
| Backup management         | `Backup.gs`                        | Reusable                                 |
| Privacy controls          | `Sanitizer.gs`                     | Reusable; audit before publication       |
| Workbook setup            | `Setup.gs`                         | Requires significant generalization      |
| Environment configuration | `Config.gs`, `Util.gs`             | Requires modification                    |
| Google Drive integration  | `DriveInbox.gs`                    | Mostly reusable                          |
| Deployment                | `scripts/`                         | Requires user-independent setup          |
| Test infrastructure       | `tests/`                           | Reusable; extend for public installation |
| Documentation             | `README.md`, `docs/`               | Requires public-facing documentation     |

There are 20 Apps Script source files, excluding the generated build marker.

The repository also has an established Node testing workflow, ESLint configuration, synthetic CSV fixtures, and controlled deployment scripts.

These are worth preserving.

## Current functional status

The latest committed `docs/STATUS.md` records 73 passing local tests and successful DEV source synchronization.

It also documents that:

* One card account has undergone manual import and duplicate testing.
* Several other accounts remain unaccepted.
* One bank account lacks a current representative export for acceptance testing.
* Some historical identifiers generate warnings or require additional import evidence.
* Remote Apps Script execution remains constrained.
* Complete live validation of the latest implementation is not established.

There is also an inconsistency in the status document: it records reported successful DEV runs while retaining an older statement that live execution is unverified.

This should be reconciled before publication.

**Passing unit tests and successfully uploading Apps Script source do not establish that a new user can install and operate the application.**

For a public release, installation itself needs to become a tested workflow.

---

# 2. Changes Required Before Publication

I would divide the work into three priorities.

| Priority | Meaning                                                                         |
| -------- | ------------------------------------------------------------------------------- |
| P0       | Required before making the public repository available                          |
| P1       | Required before presenting the application as a functional tool for other users |
| P2       | Useful improvements that should not block the initial release                   |

## P0 — Protect Your Personal Information

This is the first task, and it should be completed before creating the public repository.

### 2.1 Do not simply change the existing repository to public

Your current repository was developed against your personal financial workbook.

Even though the current source tree appears to have several privacy protections, Git history may contain information that is no longer present in the current files.

Potential exposures include:

* Historical bank or credit-card transactions.
* Account numbers and account suffixes.
* Personal email addresses.
* Google spreadsheet IDs.
* Apps Script deployment IDs.
* Google Drive folder IDs.
* Credentials or authorization files.
* Debugging output containing private transaction information.
* Historical configuration files.

The current `.gitignore` protects several of these categories, and `scripts/validate-privacy.mjs` provides some automated protection.

However, that script does not establish that all Git history is safe. Its checks focus on current fixtures, selected secret patterns, and specific local configuration boundaries.

### Required action

Create the public repository from a clean snapshot of the approved source files.

Do not transfer the original Git history unless a separate historical privacy review establishes that it is safe.

For example:

```powershell
# Starting from a reviewed public-source directory

git init
git add .
git commit -m "Initial public release"
git branch -M main
git remote add origin <NEW_PUBLIC_REPOSITORY_URL>
git push -u origin main
```

This is an example of the eventual publishing procedure, not a command to execute against your existing working repository.

Retain the original private repository and its history.

A new repository with a clean initial commit is considerably simpler than trying to sanitize years of development history.

---

# 3. P1 — Remove Personal Workbook Dependencies

This is the largest architectural change required.

## 3.1 The application currently assumes your workbook already exists

The following source files illustrate this:

**`src/Config.gs`**

```javascript
requiredLedgerSheets: Object.freeze([
  "Sample Ledger A",
  "Sample Ledger B",
  // …one entry per installed account
])
```

**`src/Setup.gs`**

The `verifyWorkbook()` function requires these ten existing ledger sheets.

If they do not exist, it rejects the workbook.

The Setup workflow verifies the workbook before provisioning project sheets and import folders.

This is appropriate for your existing implementation, where protecting a known spreadsheet is the priority.

It is unsuitable for somebody installing Budget Tracker with a blank Google Sheet.

### Required change

Separate the following concepts:

| Current concept                    | Public implementation              |
| ---------------------------------- | ---------------------------------- |
| Your ten accounts                  | User-selected supported accounts   |
| Your workbook                      | User's bound spreadsheet           |
| Required ledger sheets             | Enabled or installed ledger sheets |
| Your workbook's existing structure | Documented template structure      |
| Existing financial data            | User's independently imported data |

The institution adapters should remain available, but the program should not require every supported account to exist in every user's workbook.

For example, a person with only one credit card should not have to create brokerage, bank, wallet, and other card ledger sheets.

**Recommended behavior:** The importer should validate only the enabled destination ledgers, while Setup should create or provision the necessary supported ledger sheets.

The program should still fail safely when an existing ledger has an incompatible schema.

Do not weaken schema validation to make generic installation possible.

---

## 3.2 Separate account definitions from source formats

Your current `SourceRegistry.gs` already makes a useful distinction between accounts and source formats.

For example:

```text
Account: wallet

Source formats:
    wallet_4
    wallet_15

Destination:
    Sample Wallet
```

Preserve that architecture.

However, the account registry currently encodes the structure of your specific workbook.

A public tool needs to distinguish between a supported financial institution and a financial account belonging to a user.

For example:

```text
Supported source format:
    card_csv

User account:
    My Travel Card

Destination:
    Travel Card

Account detection:
    Configured evidence
```

This is important because two users could have different accounts from the same institution.

One user could also have multiple accounts at the same institution.

### Recommended scope

Do not immediately implement a fully generic CSV mapping engine.

Instead, retain the existing adapter registry and allow users to configure instances of supported account types.

This preserves your working parsers and identity rules without making every source-format definition editable.

---

# 4. P1 — Make Installation Independent of Your Google Account

This is the second major issue.

## 4.1 The current deployment process is developer-specific

The current configuration contains fields such as:

```json
{
  "environment": "DEV",
  "claspUser": "budget-tracker-dev",
  "expectedGoogleAccount": "REPLACE_WITH_GOOGLE_ACCOUNT_EMAIL",
  "devScriptId": "REPLACE_WITH_DEV_SCRIPT_ID",
  "devProjectId": "REPLACE_WITH_STANDARD_CLOUD_PROJECT_ID",
  "devSpreadsheetId": "REPLACE_WITH_DEV_SPREADSHEET_ID",
  "productionSpreadsheetId": "REPLACE_WITH_PRODUCTION_SPREADSHEET_ID"
}
```

This is a good safeguard for your personal development environment.

It is not an appropriate installation requirement for ordinary users.

A public user should not need to know what `clasp`, a Google Cloud project ID, or a production spreadsheet ID is.

### Recommended public installation model

Provide a Google Sheets template with an Apps Script project attached.

The installation experience should be:

1. Open the Budget Tracker template.
2. Select **File → Make a copy**.
3. Open the copied workbook.
4. Authorize the Apps Script application.
5. Run Budget Tracker Setup.
6. Enable the desired financial accounts.
7. Import the first CSV.

This would remove most of the technical work from the user's installation process.

### Important distinction

A GitHub repository containing Apps Script source files is not automatically a distributable Google Sheets template.

You will need to create and test the actual template separately.

The published template must contain the correct script and avoid references to your private Drive resources.

A copy must also receive or establish its own configuration and storage locations.

---

## 4.2 Generalize the environment guard without removing it

The current `BT.Util.requireDevSpreadsheet()` function checks:

* The environment is DEV.
* A configured spreadsheet ID exists.
* The spreadsheet ID matches.
* The active workbook matches the configured spreadsheet.

These are useful protections.

I would not remove them simply to make the program public.

Instead, introduce a distinction between development restrictions and runtime ownership.

Conceptually:

```text
Development installation
    Explicit DEV spreadsheet required
    Strict deployment target guard
    Production writes prohibited

Public installation
    Uses the user's copied workbook
    Initializes its own configuration
    Never references another installation
```

For a bound public script, the active spreadsheet can establish the workbook being configured, subject to an explicit setup and authorization process.

Your personal DEV deployment restrictions should remain in the private repository or in dedicated developer tooling.

---

# 5. P1 — Provide a Usable Google Sheets Template

Currently, the application is intended to integrate with your established budget spreadsheet.

That is different from distributing a complete tool.

Users need a compatible workbook.

## Recommended template

A public workbook could initially contain:

| Sheet              | Purpose                                            |
| ------------------ | -------------------------------------------------- |
| Start Here         | Installation instructions and current setup status |
| Accounts           | Supported accounts and user configuration          |
| Transactions       | Optional consolidated transaction view             |
| Individual ledgers | Transaction storage for enabled accounts           |
| Import Report      | Most recent import results                         |
| Import Review      | Transactions requiring user attention              |

The exact names can differ. Reuse existing `_Budget Tracker` sheets when they satisfy the need.

The objective is to avoid duplicating existing reporting functionality.

### Do not distribute your complete personal workbook

Build a new template that contains only the structures necessary for Budget Tracker.

Do not include:

* Your personal financial transactions.
* Your household budget.
* Personal investment tracking.
* Existing backup history.
* Historical import logs.
* Private spreadsheet formulas unrelated to the importer.
* The existing AI-derivative workbook workflow.

### Keep the template simple

I would avoid rebuilding your entire budgeting system for v1.

A clean transaction-import workbook is a sufficient initial product.

Budgeting features can follow after the importer is stable.

---

# 6. P1 — Improve First-Time Setup

Your current Setup implementation contains a substantial amount of code dedicated to preserving and migrating the structure of your existing workbook.

`src/Setup.gs` is approximately 33 KB, making it the largest Apps Script source file.

Much of this complexity is justified for protecting an existing financial spreadsheet.

However, new public users should not need historical migrations on their first installation.

## Recommended approach

Separate two responsibilities:

**Fresh installation**

Creates the project configuration, required sheets, and Google Drive folders.

**Existing installation repair**

Validates and repairs an established installation while preserving existing data.

These can remain within the same source file and reuse existing helpers. A large refactor is unnecessary.

The critical requirement is that an empty installation should follow a straightforward path without invoking historical migration logic unnecessarily.

### Setup should handle

* Confirming the selected workbook.
* Creating the import folders.
* Creating the configuration tables.
* Provisioning enabled ledgers.
* Establishing backup storage.
* Validating permissions.
* Displaying the next required action.

A new user should not need to enter Script Properties manually.

---

# 7. P1 — Make the Existing Configuration Understandable

This is an area where your recent changes already help.

The current configuration uses separate tables for:

* Accounts.
* Source formats.
* Detection rules.
* Column guidance.

It also represents individual detection rules on separate rows.

Preserve this work.

However, a public user should encounter a simpler first layer of configuration.

For example:

| Account            | Institution     | Destination         | Enabled |
| ------------------ | --------------- | ------------------- | ------- |
| Personal Checking  | Sample Bank     | Personal Checking   | TRUE    |
| Travel Credit Card | Sample Card Co. | Travel Credit Card  | TRUE    |
| Wallet             | Sample Wallet   | Wallet Transactions | FALSE   |

The source-format definitions, identity strategies, and detection rules can remain available in an advanced configuration area.

**Do not make the importer depend on users understanding parser implementation details.**

The first public release does not need support for arbitrary bank CSV formats.

It needs a straightforward way to activate the formats the application already supports.

---

# 8. P1 — Test the Public Installation and Financial Data Behavior

The current tests are worth preserving.

They cover substantially more than a typical small Apps Script project, including source detection, transaction identity, deduplication, and workbook workflows.

The missing testing category is public installation.

## Required additional acceptance tests

| Test                         | Required result                                                  |
| ---------------------------- | ---------------------------------------------------------------- |
| Fresh workbook setup         | Creates a functional installation                                |
| Second setup                 | Preserves configuration and transaction data                     |
| Single-account installation  | Does not require unrelated accounts                              |
| User-customized account name | Imports to the configured destination                            |
| New CSV import               | Adds expected transactions                                       |
| Repeated CSV                 | Adds zero duplicate transactions                                 |
| Overlapping CSV              | Correctly reconciles existing records                            |
| Ambiguous source             | Rejects without guessing                                         |
| Malformed source             | Rejects without corrupting ledgers                               |
| Backup verification          | Confirms a recoverable copy exists                               |
| Write failure                | Reports the failure without falsely marking the file successful  |
| Second independent user      | Cannot read or modify the first user's workbook or Drive folders |

The last test is especially important.

An application might work perfectly in your Google account while failing to isolate another user's installation.

### Financial correctness

Before release, reconcile the existing discrepancies described in `docs/STATUS.md`.

In particular, preserve the current distinction between:

* Exact duplicate transactions.
* Same-identifier transactions with different data.
* Unrecognized or ambiguous source files.

Do not simplify deduplication by removing the logic that protects against lost or duplicated financial records.

---

# 9. P0/P1 — Documentation and Repository Changes

Your current documentation is concise and generally organized around authoritative specifications and acceptance criteria.

I would preserve that approach.

However, the README is currently written for a developer continuing your existing project.

A public repository needs a different entry point.

## Recommended final documentation

| File                        | Purpose                                     | Action              |
| --------------------------- | ------------------------------------------- | ------------------- |
| `README.md`                 | Explain the application and installation    | Rewrite             |
| `LICENSE`                   | Define reuse and redistribution rights      | Add                 |
| `docs/INSTALL.md`           | Installation instructions                   | Add                 |
| `docs/SUPPORTED_FORMATS.md` | Supported institutions and CSV requirements | Add                 |
| `docs/TROUBLESHOOTING.md`   | Common import and authorization failures    | Add if needed       |
| `docs/SPEC.md`              | Technical implementation contract           | Preserve and update |
| `docs/ACCEPTANCE.md`        | Release acceptance requirements             | Preserve and update |
| `docs/STATUS.md`            | Current development status                  | Update              |
| `AGENTS.md`                 | Contributor/agent instructions              | Update              |
| `CONTRIBUTING.md`           | Contributor guidance                        | Optional            |

I would not add extensive architectural documentation, decision logs, or developer manuals until there is a demonstrated need.

### README structure

The public README should answer five questions:

1. What does Budget Tracker do?
2. What banks and CSV formats does it support?
3. How do I install it?
4. How do I import my first transaction file?
5. Where is my financial data stored?

Add a few screenshots of the sanitized workbook.

Most importantly, provide the template link near the beginning of the README.

A public application should not require reading technical documentation before installation.

---

# 10. Licensing and Distribution

The current repository does not contain a `LICENSE` file.

Adding one is necessary if you intend to explicitly grant others permission to reuse, modify, and redistribute the project.

For a conventional permissive open-source release, MIT is a straightforward option.

It permits reuse and modification while retaining the required copyright and license notices.

Before choosing a license, verify that all source code and any included spreadsheet template content are yours to distribute or are appropriately licensed.

### Versioning

The current `package.json` identifies version `0.1.0`.

I would keep the initial public release in the `0.x` series until installation and importer behavior have been demonstrated independently of your personal workbook.

A version number does not need to imply that every possible banking format is supported.

The release notes should clearly identify the supported functionality and known limitations.

---

# 11. Features I Would Deliberately Exclude From the Public v1

The main risk is expanding the project into a general financial platform before the existing importer is fully operational.

I would keep these features outside the initial release:

| Feature                                     | Reason to defer                                             |
| ------------------------------------------- | ----------------------------------------------------------- |
| Direct bank connections                     | Substantially changes security and maintenance requirements |
| Plaid or similar integrations               | Introduces external services and additional complexity      |
| AI financial analysis                       | Not necessary for reliable transaction import               |
| Investment portfolio tracking               | Separate data model and functionality                       |
| PDF statement ingestion                     | Requires additional parsing logic                           |
| Universal CSV mapping                       | Can destabilize supported formats                           |
| Automatic financial categorization          | Separate feature with its own correctness requirements      |
| Multi-user collaboration                    | Changes permissions and ownership assumptions               |
| Financial dashboards                        | Should follow reliable transaction ingestion                |
| Marketplace or one-click installation       | Separate distribution architecture and review process       |

The public application should have a narrow, understandable purpose:

> Budget Tracker imports supported bank and credit-card CSV exports into Google Sheets, detects duplicate transactions, and preserves an auditable import history.

That is enough functionality to justify a standalone project.

---

# 12. Recommended Implementation Plan

I would implement the changes in six stages.

| Stage                       | Work                                                                 | Completion requirement                                           |
| --------------------------- | -------------------------------------------------------------------- | ---------------------------------------------------------------- |
| 1. Preserve private project | Establish a stable private baseline and protect personal data        | Existing workbook and development workflow remain unchanged      |
| 2. Generalize application   | Remove personal workbook and account dependencies                    | Application operates against independent workbook configurations |
| 3. Create template          | Build an empty workbook with compatible Apps Script                  | New user can create a working copy                               |
| 4. Validate functionality   | Execute public acceptance tests against fresh installations          | Import, deduplication, backup, and privacy tests pass            |
| 5. Prepare repository       | Documentation, license, fixtures, privacy review, release automation | Clean public source snapshot is ready                            |
| 6. Publish                  | Create public repository and initial tagged release                  | Installation instructions and template are accessible            |

## Stage 1 — Preserve the existing project

Before modifying anything, establish a baseline of the private implementation.

Record:

* Current commit.
* Current successful tests.
* Known live-acceptance gaps.
* Deployment configuration.
* Workbook backup.
* Current DEV and production script associations.

Do not start by restructuring the source tree.

## Stage 2 — Generalize the application

These are the files I expect to require changes.

| File                            | Expected change                                                            |
| ------------------------------- | -------------------------------------------------------------------------- |
| `src/Config.gs`                 | Remove mandatory personal-account list from generic runtime behavior       |
| `src/Util.gs`                   | Support independently configured installations                             |
| `src/Setup.gs`                  | Fresh installation and configurable ledger provisioning                    |
| `src/SourceRegistry.gs`         | Separate supported formats from user account instances                     |
| `src/Schema.gs`                 | Support generated destination schemas                                      |
| `src/ImportController.gs`       | Resolve user-configured destinations                                       |
| `src/LedgerWriter.gs`           | Preserve identity and writing behavior with configured destinations        |
| `src/HealthAudit.gs`            | Audit installed ledgers rather than requiring all personal ledgers         |
| `src/Sanitizer.gs`              | Check installed ledgers                                                    |
| `src/IntegrationEntrypoints.gs` | Remove fixed ten-ledger assumptions from public acceptance                 |
| `scripts/dev-target.mjs`        | Keep personal DEV protection separate from public installation             |
| `scripts/push-dev.mjs`          | Preserve guarded developer deployment without making it a user requirement |

This is an expected change map, not an instruction to edit every file. The implementation should trace the actual dependencies and change the smallest required set.

## Stage 3 — Create the public template

Build the blank workbook, attach the Apps Script code, and verify it can be copied.

This should be a distinct deliverable from the repository itself.

## Stage 4 — Acceptance testing

Test at least two independent installations.

One should use a minimal configuration.

The other should use multiple accounts, including accounts with similar CSV formats.

The test needs to exercise the actual Google Sheets menu and Google Drive operations.

## Stage 5 — Repository preparation

Create a new repository from the approved source snapshot.

Add the public README, license, synthetic fixtures, and installation instructions.

Do not publish the existing development history by default.

## Stage 6 — Public release

Publish an initial release with an explicit list of supported formats and limitations.

Do not claim that all eleven source formats are fully validated until each has met the applicable acceptance requirements.

---

# 13. What I Would Change About the Overall Project Direction

There are two possible directions.

### Option A — Open-source your personal Budget Tracker

Other users receive the source code, configure their own workbook, and modify the program as needed.

This requires fewer application changes.

However, it primarily serves developers comfortable working with Google Apps Script.

### Option B — Distribute Budget Tracker as an installable Google Sheets tool

Other users make a copy of a template, enable their accounts, and import CSV files without modifying code.

This requires more setup work but makes the software usable by a substantially broader audience.

**The implementation plan above assumes Option B**, because your stated objective is to share the project as a tool others can use, rather than simply publish the source code.

The repository can still support developers who want to extend it.

---

# Final Recommendation

Preserve the original private repository as your private implementation.

Create a new public repository with a clean history and a generalized version of the same application.

For the first release, establish these five deliverables:

| Deliverable                     | Definition of done                                                            |
| ------------------------------- | ----------------------------------------------------------------------------- |
| Public source                   | No personal configuration, financial data, credentials, or unreviewed history |
| Google Sheets template          | A user can make a copy and initialize an independent installation             |
| Supported account configuration | A user can enable supported accounts without editing source code              |
| Reliable CSV import             | Tested parsing, routing, deduplication, backups, and failure handling         |
| Installation documentation      | A nondeveloper can complete installation and import a CSV                     |

**Do not begin this effort by adding more features or rewriting the importer.**

The critical change is to move from a system designed around your specific budget workbook to a reusable application that can operate against any correctly initialized Budget Tracker workbook.

That is the boundary between your current personal engineering project and a distributable software tool.

**Review limitation:** This was a read-only review of the connected repository, its current source, and recorded test evidence. I did not execute the test suite or Apps Script against your live workbook, and I did not complete a historical secret scan. No repository files or Google resources were modified.
