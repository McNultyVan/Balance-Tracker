BT.ProductionSetup = {
  projectSheetNames: function () {
    return [BT.Config.configSheet, BT.Config.statusSheet, BT.Config.duplicateSheet,
      BT.Config.historySheet, BT.Config.reviewSheet, BT.Config.logSheet];
  },

  // First-install discovery. Each registered ledger is found by exact name, else by one
  // normalized-equivalent name (BT.Setup.resolveLedgerSheet), and recorded under the sheet's actual
  // name. A sheet whose headers are not a supported ledger, or more than one equivalent sheet, is
  // not adopted: its account starts disabled and the issue is reported, so one unrecognized sheet
  // never blocks the application's own sheets from being installed.
  defaultConfiguration: function (spreadsheet) {
    var accounts = {};
    var issues = [];
    BT.SourceRegistry.allAccounts().forEach(function (registered) {
      var resolved = BT.Setup.resolveLedgerSheet(spreadsheet, registered.destinationTab);
      var sheet = resolved.sheet;
      var name = sheet ? sheet.getName() : registered.destinationTab;
      var code = resolved.issue || (sheet ? BT.Setup.ledgerSchemaIssue(sheet, registered.accountId) : null);
      if (code) issues.push({ code: "LEDGER_NOT_ADOPTED", target: name + " (" + code + ")" });
      accounts[registered.accountId] = {
        stableLedgerKey: registered.stableLedgerKey, destinationTab: sheet && !code ? name : registered.destinationTab,
        installedSheetId: null, enabled: Boolean(sheet && !code)
      };
    });
    var formats = {};
    BT.SourceRegistry.all().forEach(function (format) { formats[format.sourceFormatId] = { enabled: true }; });
    return { accounts: accounts, sourceFormats: formats, rules: BT.SourceRegistry.defaultDetectionRules(), issues: issues };
  },

  // Read-only plan for one enabled ledger. Business columns stay where they are: a recognized
  // header is kept, a recognized alias is renamed in place to its destination header, and an
  // unmapped header is left untouched. Only a header that maps to more than one field rejects the
  // ledger, which is then left unchanged while Setup continues with the others. A pre-existing
  // old-style (basic) Google Sheets filter on the sheet blocks the ledger the same way, before any
  // header or table inspection, since native-table adoption over a legacy filter is unsafe.
  //
  // A populated ledger (one or more data rows) is never restructured: no title row, no column
  // changes, no audit-column append or backfill, no table resize. Its native table at the header
  // cell is the ledger: it is adopted as-is (any name, unchanged column metadata) with zero mutation.
  // No table rejects it as NATIVE_TABLE_REQUIRED; content touching the table rejects it as
  // ADJACENT_LEDGER_CONTENT; content separated from the table is ignored. Only a ledger with zero
  // data rows (new or genuinely empty) is still fully normalized below.
  ledgerPlan: function (spreadsheet, account, configuration, metadata) {
    var sheet = spreadsheet.getSheetByName(account.destinationTab);
    if (!sheet) return { account: account, action: "CREATE_LEDGER", destinationTab: account.destinationTab };
    var reject = function (reason, blocked) { return { account: account, action: "REJECT", sheet: sheet, reason: reason, blocked: Boolean(blocked) }; };
    if (sheet.getFilter()) return reject("LEGACY_FILTER_PRESENT", true);
    var headerRow;
    var region;
    try {
      headerRow = BT.Schema.ledgerHeaderRow(sheet, account.accountId);
      region = BT.Tables.ledgerRegion(spreadsheet, sheet, headerRow, account.accountId, { metadata: metadata });
    } catch (error) {
      return reject(BT.Util.safeError(error));
    }
    // A populated ledger is read only inside its native table; an empty one across its header row,
    // since normalizing it may extend its table over every header column.
    var headers = region.populated ? region.headers :
      sheet.getRange(headerRow, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(function (value) { return String(value || "").trim(); });
    var adapters = BT.SourceRegistry.resolved(configuration).filter(function (adapter) { return adapter.accountId === account.accountId; });
    var renamed = headers.slice();
    for (var column = 0; column < headers.length; column += 1) {
      var header = headers[column];
      if (!header || header === "Notes" || BT.Schema.auditFields.indexOf(header) !== -1) continue;
      var owners = {};
      try {
        adapters.forEach(function (adapter) {
          var field = BT.Schema.fieldForHeader(adapter, header);
          if (field && !owners[field]) owners[field] = adapter;
        });
      } catch {
        return reject("AMBIGUOUS_LEDGER_HEADER: " + header);
      }
      var fields = Object.keys(owners);
      if (fields.length > 1) return reject("AMBIGUOUS_LEDGER_HEADER: " + header);
      if (!fields.length) continue;
      var canonical = BT.Schema.destinationHeader(owners[fields[0]], fields[0]);
      if (canonical !== header && headers.indexOf(canonical) === -1 && renamed.indexOf(canonical) === -1) renamed[column] = canonical;
    }
    var compatible = adapters.filter(function (adapter) {
      return adapter.fields.every(function (field) {
        return BT.Schema.aliasesForField(adapter, field).some(function (alias) { return renamed.indexOf(alias) !== -1; });
      });
    });
    if (!compatible.length) return reject("UNRECOGNIZED_LEDGER_SCHEMA");
    // Content touching a ledger table blocks it whether or not it has rows; a missing table blocks
    // only a populated ledger, since an empty one is normalized below.
    if (region.issue && (region.populated || region.table)) return reject(region.issue, true);
    if (region.populated) {
      return { account: account, adapter: compatible[0], action: "NONE", sheet: sheet, headerRow: headerRow,
        headers: headers, lastDataRow: region.lastDataRow };
    }
    var table = region.table;
    var lastDataRow = headerRow;
    var missingAudit = BT.Schema.auditFields.filter(function (auditHeader) { return renamed.indexOf(auditHeader) === -1; });
    var auditColumns = BT.Schema.auditFields.map(function (auditHeader) { return renamed.indexOf(auditHeader); }).filter(function (index) { return index !== -1; });
    var finalHeaders = renamed.concat(missingAudit);
    var titleNeeded = headerRow === 1;
    var auditHidden = !missingAudit.length && (!sheet.isColumnHiddenByUser || auditColumns.every(function (index) { return sheet.isColumnHiddenByUser(index + 1); }));
    var current = !titleNeeded && !missingAudit.length && renamed.join("\u001f") === headers.join("\u001f") &&
      BT.Tables.ledgerTableCurrent(table, finalHeaders, lastDataRow) && (!sheet.getFrozenRows || sheet.getFrozenRows() === 2) && auditHidden;
    return { account: account, adapter: compatible[0], action: current ? "NONE" : "NORMALIZE_LEDGER", sheet: sheet,
      headerRow: headerRow, headers: headers, renamed: renamed, missingAudit: missingAudit, finalHeaders: finalHeaders,
      lastDataRow: lastDataRow };
  },

  preview: function () {
    var spreadsheet = BT.Util.requireInstallationSpreadsheet({ allowUninitialized: true });
    var metadata = BT.Tables.metadata(spreadsheet);
    if (!metadata) throw new Error("ADVANCED_SHEETS_REQUIRED");
    var projectPlan = BT.ProjectSheets.plan(spreadsheet, { metadata: metadata });
    var configuration = projectPlan.configuration;
    var actions = projectPlan.actions.slice();
    var issues = projectPlan.issues.slice();
    var ledgerPlans = [];
    var rejectedLedgers = [];
    BT.SourceRegistry.allAccounts().forEach(function (registered) {
      var account = configuration.accounts[registered.accountId];
      if (!account.enabled) return;
      // An enabled ledger whose sheet name could not be safely resolved is rejected (its issue is
      // already reported), never recreated as a new sheet beside the one the user has.
      var unresolved = projectPlan.unresolvedLedgers[registered.accountId];
      if (unresolved) {
        rejectedLedgers.push({ account: Object.assign({ accountId: registered.accountId }, account), action: "REJECT", reason: unresolved, blocked: false });
        return;
      }
      var plan = BT.ProductionSetup.ledgerPlan(spreadsheet, Object.assign({ accountId: registered.accountId }, account), configuration, metadata);
      if (plan.action === "REJECT") {
        rejectedLedgers.push(plan);
        issues.push({ code: plan.blocked ? "LEDGER_BLOCKED" : "LEDGER_REJECTED", target: account.destinationTab + " (" + plan.reason + ")" });
        return;
      }
      ledgerPlans.push(plan);
      if (plan.action !== "NONE") actions.push({ code: plan.action, target: account.destinationTab });
    });
    var properties = BT.Util.getScriptProperties();
    [BT.Config.inboxFolderIdProperty, BT.Config.processedFolderIdProperty, BT.Config.rejectedFolderIdProperty, BT.Config.backupsFolderIdProperty].forEach(function (property) {
      var folderId = properties.getProperty(property);
      var valid = Boolean(folderId);
      if (folderId) {
        try { DriveApp.getFolderById(folderId); } catch { valid = false; }
      }
      if (!valid) actions.push({ code: "CREATE_OR_BIND_FOLDER", target: property });
    });
    return { status: "PREVIEW", spreadsheet: spreadsheet, configuration: configuration, projectPlan: projectPlan, ledgerPlans: ledgerPlans,
      rejectedLedgers: rejectedLedgers, actions: actions, issues: issues,
      summary: actions.concat(issues).map(function (action) { return action.code + ": " + action.target; }) };
  },

  snapshotUnrelated: function (spreadsheet, ledgerPlans) {
    var managed = new Set(BT.ProductionSetup.projectSheetNames());
    ledgerPlans.forEach(function (plan) { if (plan.sheet) managed.add(plan.sheet.getName()); });
    var metadata = BT.Tables.metadata(spreadsheet);
    var metadataBySheet = {};
    (metadata && metadata.sheets || []).forEach(function (entry) {
      if (entry.properties) metadataBySheet[String(entry.properties.sheetId)] = entry.tables || [];
    });
    var snapshot = {};
    spreadsheet.getSheets().forEach(function (sheet) {
      if (managed.has(sheet.getName())) return;
      var range = sheet.getDataRange();
      var formulas = range.getFormulas();
      snapshot[String(sheet.getSheetId())] = {
        name: sheet.getName(), values: BT.Identity.hash(JSON.stringify(range.getValues())),
        formulaMask: BT.Identity.hash(JSON.stringify(formulas.map(function (row) { return row.map(Boolean); }))),
        tables: BT.Identity.hash(BT.Identity.stableStringify(metadataBySheet[String(sheet.getSheetId())] || []))
      };
    });
    return snapshot;
  },

  verifyUnrelated: function (spreadsheet, snapshot) {
    var metadata = BT.Tables.metadata(spreadsheet);
    var metadataBySheet = {};
    (metadata && metadata.sheets || []).forEach(function (entry) {
      if (entry.properties) metadataBySheet[String(entry.properties.sheetId)] = entry.tables || [];
    });
    Object.keys(snapshot).forEach(function (sheetId) {
      var sheet = BT.Setup.sheetById(spreadsheet, Number(sheetId));
      if (!sheet) throw new Error("UNRELATED_SHEET_REMOVED");
      if (sheet.getName() !== snapshot[sheetId].name) throw new Error("UNRELATED_SHEET_RENAMED");
      var range = sheet.getDataRange();
      if (BT.Identity.hash(JSON.stringify(range.getValues())) !== snapshot[sheetId].values) throw new Error("UNRELATED_SHEET_CHANGED");
      var formulas = range.getFormulas();
      var formulaMask = BT.Identity.hash(JSON.stringify(formulas.map(function (row) { return row.map(Boolean); })));
      if (formulaMask !== snapshot[sheetId].formulaMask) throw new Error("UNRELATED_FORMULA_STRUCTURE_CHANGED");
      if (formulas.some(function (row) { return row.some(function (formula) { return String(formula).indexOf("#REF!") !== -1; }); })) {
        throw new Error("FORMULA_REFERENCE_FAILURE");
      }
      var tableHash = BT.Identity.hash(BT.Identity.stableStringify(metadataBySheet[String(sheetId)] || []));
      if (tableHash !== snapshot[sheetId].tables) throw new Error("UNRELATED_TABLE_METADATA_CHANGED");
    });
  },

  createLedger: function (spreadsheet, account) {
    var step = function (operation, callback) { return BT.Setup.step(account.destinationTab, operation, callback); };
    var headers = BT.Schema.businessHeadersForAccount(account.accountId).concat(BT.Schema.auditFields);
    var created = step("create ledger sheet", function () { return spreadsheet.insertSheet(account.destinationTab); });
    step("write ledger headers", function () {
      if (created.getMaxColumns() < headers.length) created.insertColumnsAfter(created.getMaxColumns(), headers.length - created.getMaxColumns());
      created.getRange(1, 1, 2, headers.length).setValues([[account.destinationTab].concat(Array(headers.length - 1).fill("")), headers]);
      created.setFrozenRows(2);
      SpreadsheetApp.flush();
    });
    step("create ledger table", function () { BT.Tables.ensureLedgerTable(spreadsheet, account.accountId, created, headers, 2, 2); });
    step("hide audit columns", function () { created.hideColumns(headers.length - BT.Schema.auditFields.length + 1, BT.Schema.auditFields.length); });
    return created;
  },

  // Normalizes one empty ledger in place (populated ledgers are never planned for this): title row
  // above a row-1 header, alias renames, trailing audit columns, one adopted or created native
  // table, frozen title/header rows, and hidden audit columns. The table is then verified to still
  // hold no data rows.
  normalizeLedger: function (spreadsheet, plan) {
    var account = plan.account;
    if (plan.action === "CREATE_LEDGER") return BT.ProductionSetup.createLedger(spreadsheet, account);
    var sheet = plan.sheet;
    var name = sheet.getName();
    var step = function (operation, callback) { return BT.Setup.step(name, operation, callback); };
    var headerRow = plan.headerRow;
    if (headerRow === 1) {
      step("insert ledger title row", function () {
        var dataThrough = BT.LedgerWriter.dataThrough({ sheet: sheet, headers: plan.renamed, headerRow: 1 }, plan.adapter);
        sheet.insertRowsBefore(1, 1);
        sheet.getRange(1, 1, 1, 1).setValues([[BT.Schema.ledgerTitle(name, "", dataThrough)]]);
        if (dataThrough) BT.Util.getScriptProperties().setProperty(BT.Config.dataThroughPrefix + (account.stableLedgerKey || name), dataThrough);
      });
      headerRow = 2;
    }
    var lastDataRow = plan.lastDataRow + (headerRow - plan.headerRow);
    var headers = plan.finalHeaders;
    if (plan.renamed.join("\u001f") !== plan.headers.join("\u001f") || plan.missingAudit.length) {
      step("write ledger headers", function () {
        if (sheet.getMaxColumns() < headers.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
        sheet.getRange(headerRow, 1, 1, headers.length).setValues([headers]);
      });
    }
    var auditColumns = BT.Schema.auditFields.map(function (header) { return headers.indexOf(header); });
    step("adopt or create ledger table", function () {
      SpreadsheetApp.flush();
      BT.Tables.ensureLedgerTable(spreadsheet, account.accountId, sheet, headers, headerRow, lastDataRow);
    });
    step("freeze and hide audit columns", function () {
      sheet.setFrozenRows(2);
      var first = Math.min.apply(null, auditColumns);
      if (Math.max.apply(null, auditColumns) - first === auditColumns.length - 1) sheet.hideColumns(first + 1, auditColumns.length);
      else auditColumns.forEach(function (column) { sheet.hideColumns(column + 1, 1); });
    });
    step("verify ledger rows", function () {
      var region = BT.Tables.ledgerRegion(spreadsheet, sheet, headerRow, account.accountId);
      if (!region.table || region.issue || region.lastDataRow !== lastDataRow) throw new Error("LEDGER_ROW_COUNT_MISMATCH");
    });
    return sheet;
  },

  nativeTableActions: ["CREATE_NATIVE_TABLE", "UPDATE_NATIVE_TABLE"],

  // Setup order: inspect (read-only preview), validate, back up, build and verify the three owned
  // sheets, normalize each ledger, verify unrelated sheets, then report. A run with nothing to
  // repair makes no backup and reports "No repairs required". A run whose only actions retry
  // project native tables over already-correct cells makes no backup either; a native table Google
  // still rejects is reported as a warning while its plain range stays in use.
  apply: function (options) {
    options = options || {};
    return BT.Util.withDocumentLock(function () {
      var preview = BT.ProductionSetup.preview();
      var spreadsheet = preview.spreadsheet;
      var blockedDetails = function (tab, reason) {
        if (reason === "LEGACY_FILTER_PRESENT") {
          return "LEGACY_FILTER_PRESENT: " + tab + " contains an old-style Google Sheets filter. " +
            "Remove the existing filter on " + tab + ", manually convert the ledger range to a native Google Sheets table, then run Setup again.";
        }
        if (reason === "NATIVE_TABLE_REQUIRED") {
          return "NATIVE_TABLE_REQUIRED: " + tab + " has existing data but no native Google Sheets table covering it. " +
            "Convert the existing " + tab + " ledger range to a native Google Sheets table, then run Setup again.";
        }
        if (reason === "ADJACENT_LEDGER_CONTENT") {
          return "ADJACENT_LEDGER_CONTENT: " + tab + " has content in the column right of or the row below its native table. " +
            "Move that content away from the table, leaving a blank column or row, or include it in the table, then run Setup again.";
        }
        return reason;
      };
      var rejectedRows = preview.rejectedLedgers.map(function (plan) {
        var tab = plan.account.destinationTab;
        if (plan.blocked) return { item: tab, status: "BLOCKED", details: blockedDetails(tab, plan.reason) };
        return { item: tab, status: "REJECTED", details: plan.reason };
      });
      var blockedCount = preview.rejectedLedgers.filter(function (plan) { return plan.blocked; }).length;
      if (!preview.actions.length) {
        BT.ImportApproval.clear();
        if (options.bindInstallation !== false) BT.Util.bindInstallationSpreadsheet(spreadsheet);
        var idleNextAction = blockedCount ? "Address the reported blocked ledgers, then run Setup again." :
          (rejectedRows.length ? "Correct the rejected ledgers, then run Setup again." : "Analyze an Inbox file before any import.");
        BT.Reporting.show("Setup", [{ item: "Installation", status: "READY", details: "No repairs required" }].concat(rejectedRows), {
          nextAction: idleNextAction
        });
        return { status: blockedCount ? "READY_WITH_ISSUES" : "READY", actions: 0, backupId: null, rejected: rejectedRows.length, blocked: blockedCount };
      }
      var unrelated = BT.ProductionSetup.snapshotUnrelated(spreadsheet, preview.ledgerPlans);
      var file = DriveApp.getFileById(spreadsheet.getId());
      var parents = file.getParents();
      if (!parents.hasNext()) throw new Error("WORKBOOK_PARENT_FOLDER_REQUIRED");
      var parent = parents.next();
      var backupFolder = BT.Setup.getOrCreateFolder(parent, BT.Config.backupsFolderIdProperty, BT.Config.folderNames.backups);
      var needsBackup = preview.actions.some(function (action) { return BT.ProductionSetup.nativeTableActions.indexOf(action.code) === -1; });
      var backup = needsBackup ? BT.Backup.create(spreadsheet, "Repair") : null;
      try {
        var folders = { backups: backupFolder };
        folders.inbox = BT.Setup.getOrCreateFolder(parent, BT.Config.inboxFolderIdProperty, BT.Config.folderNames.inbox);
        folders.processed = BT.Setup.getOrCreateFolder(parent, BT.Config.processedFolderIdProperty, BT.Config.folderNames.processed);
        folders.rejected = BT.Setup.getOrCreateFolder(parent, BT.Config.rejectedFolderIdProperty, BT.Config.folderNames.rejected);
        var skippedTables = BT.ProjectSheets.apply(spreadsheet, preview.projectPlan).skippedTables;
        var skippedRows = skippedTables.map(function (skipped) {
          return { item: skipped.sheet + " / " + skipped.table, status: "WARNING",
            details: "NATIVE_TABLE_SKIPPED: " + skipped.operation + " (" + skipped.code + (skipped.reason ? ": " + skipped.reason : "") + "); plain range in use" };
        });
        // Each ledger mutation is isolated: a thrown error becomes a FAILED report row so one
        // ledger's failure never blocks evaluation/reporting of the others or the rest of apply().
        var ledgerRows = preview.ledgerPlans.map(function (plan) {
          if (plan.action === "NONE") return { item: plan.account.destinationTab, status: "READY", details: "No changes required" };
          try {
            BT.ProductionSetup.normalizeLedger(spreadsheet, plan);
            return { item: plan.account.destinationTab, status: "READY", details: plan.action };
          } catch (error) {
            return { item: plan.account.destinationTab, status: "FAILED", details: BT.Util.safeError(error) };
          }
        });
        var failedCount = ledgerRows.filter(function (row) { return row.status === "FAILED"; }).length;
        BT.ProductionSetup.verifyUnrelated(spreadsheet, unrelated);
        BT.ImportApproval.clear();
        if (options.bindInstallation !== false) BT.Util.bindInstallationSpreadsheet(spreadsheet);
        var nextAction = failedCount ? "Correct the failed ledgers reported above, then run Setup again." :
          (blockedCount ? "Address the reported blocked ledgers, then run Setup again." :
          (rejectedRows.length ? "Correct the rejected ledgers, then run Setup again." :
            (skippedRows.length ? "Run Setup again to retry the skipped native tables, then analyze an Inbox file." :
              "Run Setup again to confirm no repairs are required, then analyze an Inbox file.")));
        // Setup's own outcome vocabulary (READY/READY_WITH_ISSUES) differs from Reporting.show's
        // generic PASS/PARTIAL/FAILED; a skipped native table alone would otherwise report PASS,
        // since Reporting.show never counts a WARNING row as an issue.
        var reportOutcome = (blockedCount || failedCount) ? undefined : (skippedRows.length ? "PARTIAL" : undefined);
        BT.Reporting.show("Setup", [{ item: "Installation", status: "READY", details: "Configured enabled ledgers=" + preview.ledgerPlans.length }]
          .concat(ledgerRows, skippedRows, rejectedRows), { backup: backup, nextAction: nextAction, outcome: reportOutcome });
        return { status: (blockedCount || failedCount || skippedRows.length) ? "READY_WITH_ISSUES" : "READY", actions: preview.actions.length, backupId: backup ? backup.id : null, folders: Object.keys(folders),
          rejected: rejectedRows.length, blocked: blockedCount, failed: failedCount, skippedTables: skippedRows.length };
      } catch (error) {
        error.backup = backup;
        error.projectSheetWarnings = (typeof skippedRows !== "undefined" ? skippedRows : []).concat(rejectedRows);
        throw error;
      }
    });
  }
};
