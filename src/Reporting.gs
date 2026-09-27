BT.Reporting = {
  tableColumns: Object.freeze({ history: 7, review: 14, log: 28 }),

  tableKey: function (column) {
    return Object.keys(BT.Reporting.tableColumns).find(function (key) { return BT.Reporting.tableColumns[key] === column; }) || null;
  },

  tableLastRow: function (sheet, column) {
    var key = BT.Reporting.tableKey(column);
    if (!key) return 0;
    var headerRow = BT.Tables.locateHeader(sheet, BT.Tables.definition(key));
    if (!headerRow) return 0;
    var last = headerRow;
    if (sheet.getLastRow() <= headerRow) return last;
    var values = sheet.getRange(headerRow + 1, column, sheet.getLastRow() - headerRow, 1).getValues();
    for (var index = 0; index < values.length && values[index][0] !== ""; index += 1) last = headerRow + index + 1;
    return last;
  },

  tableValues: function (sheet, column, width) {
    var key = BT.Reporting.tableKey(column);
    if (!key) return [];
    var headerRow = BT.Tables.locateHeader(sheet, BT.Tables.definition(key));
    var last = BT.Reporting.tableLastRow(sheet, column);
    if (!headerRow || !last) return [];
    return sheet.getRange(headerRow, column, last - headerRow + 1, width).getValues();
  },

  appendTable: function (sheet, column, values, backup) {
    var key = BT.Reporting.tableKey(column);
    if (!key) throw new Error("UNKNOWN_PROJECT_TABLE_COLUMN");
    var spreadsheet = sheet.getParent ? sheet.getParent() : BT.Util.requireInstallationSpreadsheet();
    BT.Tables.append(spreadsheet, key, [values]);
    return BT.Tables.enforceRetention(spreadsheet, key, backup);
  },

  formatRows: function (label, rows) {
    var unique = Array.from(new Set((rows || []).filter(function (row) { return Number.isInteger(row) && row > 0; }))).sort(function (left, right) { return left - right; });
    if (!unique.length) return label ? label + "-level" : "";
    var parts = [];
    var start = unique[0];
    var previous = unique[0];
    unique.slice(1).forEach(function (row) {
      if (row === previous + 1) { previous = row; return; }
      parts.push(start === previous ? String(start) : start + "-" + previous);
      start = row;
      previous = row;
    });
    parts.push(start === previous ? String(start) : start + "-" + previous);
    return (label ? label + " " : "") + (unique.length === 1 ? "row " : "rows ") + parts.join(", ");
  },

  affectedRows: function (row) {
    if (row.affectedRows) return row.affectedRows;
    if (row.location && row.location.rows) return BT.Reporting.formatRows(row.location.label || row.item || "", row.location.rows);
    return row.location && row.location.scope ? row.location.scope : "";
  },

  explain: function (code) {
    var explanations = {
      IDENTITY_CONFLICT: "The same transaction identifier has different details; the incoming file was not added.",
      AMBIGUOUS_IDENTICAL_ROW: "This row is identical to a row from another export, but the source has no unique ID; manual review is required.",
      WEAK_COLLISION_REVIEW: "Business fields do not prove whether these are one or two transactions; manual review is required.",
      TARGET_SCHEMA_MISMATCH: "The ledger table is missing a required business column; add it to the table manually before importing.",
      NATIVE_TABLE_REQUIRED: "The ledger has no native Google Sheets table at its header; convert the ledger range to a native table.",
      ADJACENT_LEDGER_CONTENT: "Content touches the ledger table; move it away (leave a blank column or row) or include it in the table.",
      FULL_ACCOUNT_NUMBER_EXPOSURE: "A full account identifier is stored in this ledger; only the last four characters are permitted.",
      IMPORT_APPROVAL_MISSING: "Run Analyze Import Inbox first.",
      IMPORT_APPROVAL_STALE: "Something changed since analysis; rerun Analyze Import Inbox.",
      IMPORT_APPROVAL_STALE_FILE: "This file changed, disappeared, or no longer routes the same way since analysis; it was left in the Inbox. Rerun Analyze Import Inbox.",
      IMPORT_APPROVAL_STALE_TARGET: "This ledger changed since analysis (structure or last data row); nothing was written to it and its files were left in the Inbox. Rerun Analyze Import Inbox.",
      EARLIER_LEDGER_FILE_BLOCKED: "An earlier file for this ledger was blocked, and this file's analysis depended on it; it was left in the Inbox. Rerun Analyze Import Inbox.",
      IMPORT_APPROVAL_INVALID:"The stored analysis is incomplete or damaged; rerun Analyze Import Inbox.",
      IMPORT_APPROVAL_TOO_LARGE: "The analysis is too large to store for Import; analyze fewer files at a time.",
      BACKUP_CREATE_FAILED: "The pre-change backup could not be created; no workbook change was made.",
      HISTORICAL_IDENTITY_UNSCORED: "These ledger rows could not be scored for identity, so incoming rows are not compared with them; inspect them. Import still proceeds."
    };
    return explanations[code] || code;
  },

  // options.spreadsheet and options.routingConfiguration let an operation that already opened the
  // installation spreadsheet and validated its Config reuse them.
  show: function (title, rows, options) {
    var settings = options || {};
    var spreadsheet = settings.spreadsheet || BT.Util.requireInstallationSpreadsheet();
    var sheet = spreadsheet.getSheetByName(BT.Config.statusSheet);
    if (!sheet) throw new Error("SETUP_REQUIRED");
    var failures = rows.filter(function (row) { return ["ERROR", "FAILED", "REJECTED", "REJECTED_MOVE_PENDING", "DEPENDENT_FILE_BLOCKED", "BLOCKED"].indexOf(row.status) !== -1; }).length;
    var successes = rows.filter(function (row) { return ["READY", "PASS", "SUCCESS", "REPAIRED", "REFRESHED"].indexOf(row.status) !== -1; }).length;
    var movePending = rows.filter(function (row) { return row.status === "SUCCESS_MOVE_PENDING"; }).length;
    var outcome = settings.outcome || (failures ? (successes ? "PARTIAL" : "FAILED") : (movePending ? "PARTIAL" : "PASS"));
    var next = settings.nextAction || (failures ? "Review the reported errors before retrying." : "Review the details below, then continue with the next step.");
    var stamp = BT.Util.utcTimestamp();
    var properties = BT.Util.getScriptProperties();
    var folderLinks = [
      ["Inbox", BT.Config.inboxFolderIdProperty], ["Processed", BT.Config.processedFolderIdProperty],
      ["Rejected", BT.Config.rejectedFolderIdProperty], ["Backups", BT.Config.backupsFolderIdProperty]
    ];
    var reviewLink = sheet.getSheetId ? "https://docs.google.com/spreadsheets/d/" + spreadsheet.getId() + "/edit#gid=" + sheet.getSheetId() + "&range=N:Z" : "Review table on this sheet";
    var values = [
      ["Budget Tracker — " + (BT.Util.describeEnvironment().environment || BT.Config.expectedEnvironment), "Purpose", "Import and health status for enabled transaction ledgers", "", "", ""],
      ["Latest action", title, outcome, "Updated " + stamp, "", ""],
      ["Next action", next, "", "", "", ""],
      ["Results", "Ready/success=" + successes, "Issues=" + failures, "Move pending=" + movePending, "Details=" + rows.length, ""],
      ["Import review cases", BT.Review.openCount(spreadsheet), "Persistent human-action issues begin in column N", reviewLink, "", ""],
      ["Tables", "History G:L", "Review N:Z", "Audit log AB:AM (hidden)", "", ""],
      [], [],
      ["Recovery", settings.backup ? "Pre-change backup created" : "Google Sheets version history", settings.backup ? settings.backup.name : "No new Drive copy for this action", settings.backup ? "https://docs.google.com/spreadsheets/d/" + settings.backup.id + "/edit" : "", "", ""],
      [], [],
      ["Folders", "Name", "Link", "", "", ""]
    ];
    // Backup retention is best effort: a skipped prune is a warning, never a failure.
    if (settings.backup && settings.backup.retentionSkipped === true) {
      values.splice(values.findIndex(function (row) { return row[0] === "Recovery"; }) + 1, 0,
        ["Backup retention", "WARNING", "The new backup exists; pruning older backups was skipped.", "", "", ""]);
    }
    folderLinks.forEach(function (entry) {
      var id = properties.getProperty(entry[1]);
      values.push(["Folder", entry[0], id ? "https://drive.google.com/drive/folders/" + id : "Not configured", "", "", ""]);
    });
    values.push([], [], ["Ledger freshness", "Ledger", "Data Through", "", "", ""]);
    BT.Setup.enabledLedgerAccounts(spreadsheet, settings.routingConfiguration).forEach(function (account) {
      values.push(["Data Through", account.destinationTab, properties.getProperty(BT.Config.dataThroughPrefix + account.stableLedgerKey) || "Not set", "", "", ""]);
    });
    values.push([], [], ["Latest details"], ["Item", "Status", "Details", "Affected Rows", "Review Case", "Updated At"]);
    rows.forEach(function (row) {
      values.push([row.item || "", row.status || "", row.details || "", BT.Reporting.affectedRows(row), row.reviewCase || "", stamp]);
    });
    var statusLast = sheet.getLastRow();
    sheet.getRange(1, 1, Math.max(statusLast, values.length), 6).setFontWeight("normal").setBorder(false, false, false, false, false, false);
    if (statusLast) sheet.getRange(1, 1, statusLast, 6).clearContent();
    sheet.getRange(1, 1, values.length, 6).setValues(values.map(function (row) {
      var padded = row.slice();
      while (padded.length < 6) padded.push("");
      return padded;
    }));
    sheet.setFrozenRows(2);
    BT.Reporting.formatStatus(sheet, values);
    BT.Reporting.appendTable(sheet, BT.Reporting.tableColumns.history, [stamp, title, outcome, rows.length + " detail rows", next, settings.backup ? settings.backup.name : ""], settings.backup);
    return rows;
  },

  formatStatus: function (sheet, values) {
    [220, 140, 390, 240, 170, 165].forEach(function (width, index) { sheet.setColumnWidth(index + 1, width); });
    [13, 27].forEach(function (column) { sheet.setColumnWidth(column, 34); });
    sheet.getRange(1, 1, values.length, 6).setWrap(true);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBorder(null, null, true, null, null, null);
    ["Recovery", "Folders", "Ledger freshness", "Latest details"].forEach(function (label) {
      var index = values.findIndex(function (row) { return row[0] === label; });
      if (index !== -1) sheet.getRange(index + 1, 1, 1, 6).setFontWeight("bold").setBorder(null, null, true, null, null, null);
    });
    [BT.Reporting.tableColumns.history, BT.Reporting.tableColumns.review].forEach(function (column) {
      var width = column === BT.Reporting.tableColumns.history ? BT.Tables.historyHeaders.length : BT.Tables.reviewHeaders.length;
      sheet.getRange(1, column, 3, width).setFontWeight("bold").setBorder(null, null, true, null, null, null);
    });
  },

  failure: function (title, error) {
    var code = BT.Util.safeError(error);
    var backup = error && error.backup ? error.backup : null;
    var priorRows = (error && error.projectSheetWarnings) || [];
    BT.Reporting.show(title, priorRows.concat([{ item: title, status: "FAILED", details: code, location: { scope: "Operation-level" } }]), {
      outcome: "FAILED", backup: backup,
      nextAction: backup ? "No further mutation. Review " + code + "; use the pre-change backup if recovery is required." : "No further mutation. Review " + code + " before retrying."
    });
    return code;
  },

  appendLog: function (entry, backup, spreadsheet) {
    var sheet = (spreadsheet || BT.Util.requireInstallationSpreadsheet()).getSheetByName(BT.Config.statusSheet);
    if (!sheet) throw new Error("SETUP_REQUIRED");
    return BT.Reporting.appendTable(sheet, BT.Reporting.tableColumns.log, [
      BT.Util.utcTimestamp(), entry.operation, entry.fileId || "", entry.fileHash || "", entry.accountId || "", entry.sourceFormatId || "", entry.destinationTab || "",
      entry.newCount || 0, entry.duplicateCount || 0, entry.conflictCount || 0, entry.status, entry.reason || ""
    ], backup);
  },

  successfulFileHashes: function (spreadsheet) {
    var sheet = (spreadsheet || BT.Util.requireInstallationSpreadsheet()).getSheetByName(BT.Config.statusSheet);
    if (!sheet) return {};
    var values = BT.Reporting.tableValues(sheet, BT.Reporting.tableColumns.log, BT.Setup.logHeaders.length);
    if (values.length < 2) return {};
    var headers = values[0];
    var hashColumn = headers.indexOf("File Hash");
    var statusColumn = headers.indexOf("Status");
    var hashes = {};
    values.slice(1).forEach(function (row) {
      if (["SUCCESS", "SUCCESS_MOVE_PENDING"].indexOf(row[statusColumn]) !== -1 && row[hashColumn]) hashes[row[hashColumn]] = true;
    });
    return hashes;
  },

  open: function () {
    var sheet = BT.Util.requireInstallationSpreadsheet().getSheetByName(BT.Config.statusSheet);
    if (!sheet) throw new Error("SETUP_REQUIRED");
    SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
    return sheet.getName();
  }
};
