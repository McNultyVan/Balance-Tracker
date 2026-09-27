BT.Sanitizer = {
  accountTail: function (value) {
    var compact = String(value || "").trim();
    return compact.length > 4 ? compact.slice(-4) : compact;
  },

  isExcludedHeader: function (header) {
    return /\b(?:account (?:number|id)|bank account|routing(?: number)?|iban|card number|password|passcode|credential|secret|access token|auth(?:entication)? token|oauth|api key|cvv|cvc|pin)\b/i.test(String(header));
  },

  redact: function (value) {
    if (typeof value !== "string") return value;
    return value
      .replace(/\bZ\d{8}\b/gi, function (match) { return BT.Sanitizer.accountTail(match); })
      .replace(/\b(Z\d{2}-\d{6,8}(?:-\d{1,2})?)\b/gi, function (match) { return BT.Sanitizer.accountTail(match); })
      .replace(/\b((?:account(?: number| id)?|acct|bank account|routing(?: number)?|iban|card(?: number)?)\s*[:#=-]?\s*)(\d[\d .-]{3,}\d)\b/gi, "$1[redacted]")
      .replace(/\b((?:password|passcode|credential|secret|access token|auth(?:entication)? token|oauth token|api key|cvv|cvc|pin)\s*[:=#]\s*)(\S+)/gi, "$1[redacted]");
  },

  containsProhibited: function (value) {
    return BT.Sanitizer.redact(String(value || "")) !== String(value || "");
  },

  // A header naming an account or routing number, used to find such columns outside ledgers.
  accountHeaderPattern: /\b(?:account|acct)\.?\s*(?:number|num|no\.?|#|id)(?=\W|$)|\brouting\b/i,

  // A whole cell in an account or routing column that is an account number: the brokerage `Z`-form account identifiers
  // or six or more digits. It keeps its last four; anything else in the column is left to redact().
  // A bare long number is treated as an account number only in such a column, never in free text,
  // so transaction and receipt IDs elsewhere are preserved.
  accountValue: function (value) {
    var text = typeof value === "number" && Number.isInteger(value) && value >= 0 ? String(value) : value;
    if (typeof text !== "string") return value;
    return /^\s*(?:Z\d{8}|Z\d{2}-\d{6,8}(?:-\d{1,2})?|\d{6,17})\s*$/i.test(text) ? BT.Sanitizer.accountTail(text) : value;
  },

  identityProperties: Object.freeze({ "Record ID": "recordId", "Payload Hash": "payloadHash", "Identity Basis": "identityBasis",
    "Identity Confidence": "identityConfidence", "Identity Occurrence": "identityOccurrence" }),

  // Plans privacy repairs as individual changed cells inside each enabled ledger's native table;
  // content elsewhere on the sheet is never read or written. Only a cell that must change has to
  // hold a plain value: a formula that produces an exposure cannot be repaired in place. Identity
  // audit columns already filled on a repaired row are recomputed to stay consistent; their
  // absence never blocks a repair.
  planPrivacy: function (spreadsheet) {
    var configSheet = spreadsheet.getSheetByName(BT.Config.configSheet);
    var configuration = configSheet && configSheet.getLastRow() ? BT.Setup.routingConfiguration(spreadsheet) : null;
    var metadata = BT.Tables.metadata(spreadsheet);
    return BT.Setup.enabledLedgerAccounts(spreadsheet).map(function (installed) {
      var name = installed.destinationTab;
      var sheet = installed.sheet;
      if (!sheet) throw new Error("MISSING_SHEET");
      var headerRow = BT.Schema.ledgerHeaderRow(sheet, installed.accountId);
      var region = BT.Tables.ledgerRegion(spreadsheet, sheet, headerRow, installed.accountId, { metadata: metadata, formulas: true });
      // A ledger without a safely bounded table is skipped and reported; the others are still repaired.
      if (region.issue) return { sheet: sheet, name: name, issue: region.issue, changes: [], changed: 0, changedRows: [] };
      var headers = region.headers;
      var adapter = BT.HealthAudit.adapterForSheet(name, headers, installed.accountId, configuration);
      if (!adapter) throw new Error("UNRECOGNIZED_LEDGER_SCHEMA");
      var changes = [];
      var changed = 0;
      var changedRows = [];
      region.body.forEach(function (original, index) {
        if (BT.Tables.isBlankRow(original)) return;
        var rowNumber = headerRow + 1 + index;
        var row = original.slice();
        var columns = [];
        var set = function (column, value) {
          if (region.formulas[index][column]) throw new Error("PRIVACY_FORMULA_TARGET_UNSUPPORTED: " + name + " row " + rowNumber);
          row[column] = value;
          columns.push(column);
        };
        var businessChanged = false;
        headers.forEach(function (header, column) {
          if (!header || (BT.Schema.auditFields.indexOf(header) !== -1 && header !== "Source File Name")) return;
          var sanitized = /account number|account last 4|routing number/i.test(header)
            ? BT.Sanitizer.accountTail(row[column]) : BT.Sanitizer.redact(row[column]);
          // Compared as text: Sheets returns a written last four such as "3456" as the number 3456.
          if (String(sanitized) === String(row[column])) return;
          set(column, sanitized);
          changed += 1;
          if (BT.Schema.auditFields.indexOf(header) === -1) businessChanged = true;
        });
        if (businessChanged) {
          var occurrenceColumn = headers.indexOf("Identity Occurrence");
          var occurrence = occurrenceColumn === -1 ? 1 : Number(row[occurrenceColumn]) || 1;
          var identity = null;
          Object.keys(BT.Sanitizer.identityProperties).forEach(function (header) {
            var column = headers.indexOf(header);
            if (column === -1 || row[column] === "") return;
            identity = identity || BT.Identity.decorate(adapter, BT.Adapters.mapFields(adapter, BT.Adapters.sourceObject(adapter, headers, row)), occurrence);
            var expected = identity[BT.Sanitizer.identityProperties[header]];
            if (row[column] !== expected) set(column, expected);
          });
        }
        columns.forEach(function (column) { changes.push({ row: rowNumber, column: column + 1, value: row[column] }); });
        if (columns.length) changedRows.push(rowNumber);
      });
      return { sheet: sheet, name: name, headers: headers, changes: changes, changed: changed, changedRows: changedRows };
    });
  },

  // Groups changed cells into runs of consecutive rows within one column, one write per run.
  columnRuns: function (changes) {
    var runs = [];
    changes.slice().sort(function (left, right) { return left.column - right.column || left.row - right.row; }).forEach(function (change) {
      var last = runs[runs.length - 1];
      if (last && last.column === change.column && last.row + last.values.length === change.row) last.values.push([change.value]);
      else runs.push({ row: change.row, column: change.column, values: [[change.value]] });
    });
    return runs;
  },

  // Writes changed cells in column runs and verifies each run as text (Sheets may return a written
  // digit string as a number).
  writeChanges: function (sheet, changes) {
    BT.Sanitizer.columnRuns(changes).forEach(function (run) {
      var range = sheet.getRange(run.row, run.column, run.values.length, 1);
      range.setValues(run.values);
      var text = function (rows) { return JSON.stringify(rows.map(function (row) { return String(row[0]); })); };
      if (text(range.getValues()) !== text(run.values)) throw new Error("PRIVACY_POST_WRITE_MISMATCH");
    });
  },

  // Sheets the external scan never reads: enabled ledgers (Privacy Check covers their native
  // tables; other content on those sheets is outside the ledger and left alone) and the three
  // Budget Tracker sheets, whose content the application already writes sanitized.
  externalExclusions: function (spreadsheet) {
    var excluded = {};
    BT.ProductionSetup.projectSheetNames().forEach(function (name) {
      var sheet = spreadsheet.getSheetByName(name);
      if (sheet) excluded[sheet.getSheetId()] = true;
    });
    BT.Setup.enabledLedgerAccounts(spreadsheet).forEach(function (account) {
      if (account.sheet) excluded[account.sheet.getSheetId()] = true;
    });
    return excluded;
  },

  // Read-only scan of every other sheet (disabled ledgers, holdings sheets,
  // budget sheets), one used-range read per sheet. A column whose header in the top ten rows names
  // an account or routing number has account-number cells below it reduced to the last four; any
  // other text is redacted as everywhere else. A finding whose cell holds a formula is manual: it
  // is reported for correction and never overwritten.
  planExternal: function (spreadsheet) {
    var excluded = BT.Sanitizer.externalExclusions(spreadsheet);
    var findings = [];
    spreadsheet.getSheets().forEach(function (sheet) {
      if (excluded[sheet.getSheetId()] || !sheet.getLastRow() || !sheet.getLastColumn()) return;
      var range = sheet.getDataRange();
      var values = range.getValues();
      var formulas = range.getFormulas();
      var accountColumns = {};
      values.slice(0, 10).forEach(function (row, rowIndex) {
        row.forEach(function (value, column) {
          if (!accountColumns[column] && typeof value === "string" && BT.Sanitizer.accountHeaderPattern.test(value)) {
            accountColumns[column] = { row: rowIndex, header: value.trim() };
          }
        });
      });
      values.forEach(function (row, rowIndex) {
        row.forEach(function (value, column) {
          var account = accountColumns[column] && rowIndex > accountColumns[column].row ? accountColumns[column] : null;
          var sanitized = account ? BT.Sanitizer.accountValue(value) : value;
          if (sanitized === value) sanitized = BT.Sanitizer.redact(value);
          if (sanitized === value) return;
          findings.push({ sheet: sheet, name: sheet.getName(), row: rowIndex + 1, column: column + 1,
            header: account ? account.header : "", value: sanitized, manual: Boolean(formulas[rowIndex][column]) });
        });
      });
    });
    return findings;
  },

  columnLetters: function (column) {
    var letters = "";
    for (var remaining = column; remaining > 0; remaining = Math.floor((remaining - 1) / 26)) {
      letters = String.fromCharCode(65 + ((remaining - 1) % 26)) + letters;
    }
    return letters;
  },

  // One line per sheet and column, however many cells it covers. A line shows only the first
  // cell's sanitized replacement, never an original value.
  summarizeExternal: function (findings) {
    var groups = [];
    var byKey = {};
    findings.forEach(function (finding) {
      var key = [finding.name, finding.column, finding.manual].join("\u001f");
      if (!byKey[key]) {
        byKey[key] = { name: finding.name, column: finding.column, header: finding.header, manual: finding.manual, first: finding, count: 0 };
        groups.push(byKey[key]);
      }
      byKey[key].count += 1;
    });
    return groups.map(function (group) {
      var letter = BT.Sanitizer.columnLetters(group.column);
      var label = group.name + " — " + (group.header ? group.header + " (" + letter + ")" : "Column " + letter);
      var cells = group.count + (group.count === 1 ? " cell" : " cells");
      var replacement = String(group.first.value);
      if (replacement.length > 40) replacement = replacement.slice(0, 39) + "…";
      return { sheet: group.name, manual: group.manual, text: group.manual ?
        label + ": " + cells + " produced by formulas — correct manually" :
        label + ": first " + letter + group.first.row + " → " + replacement + "; " + cells };
    });
  },

  fingerprint: function (findings) {
    return JSON.stringify(findings.map(function (finding) { return [finding.name, finding.row, finding.column, String(finding.value)]; }));
  },

  // Enabled-ledger exposures are repaired automatically, as before. Exposures elsewhere in the
  // workbook are summarized and changed only when options.confirm(lines) approves them; a caller
  // without a confirmation (no UI) declines. The approval is asked before the lock is taken and
  // holds only for the exact cells it summarized: if the scan inside the lock differs, nothing is
  // written. One pre-change backup precedes any write, only changed cells are written, and declined
  // or formula-produced findings are reported as pending in _Budget Tracker.
  privacyCheck: function (options) {
    var settings = options || {};
    var writable = function (findings) { return findings.filter(function (finding) { return !finding.manual; }); };
    var approved = null;
    if (typeof settings.confirm === "function") {
      var proposed = writable(BT.Sanitizer.planExternal(BT.Util.requireInstallationSpreadsheet()));
      if (proposed.length && settings.confirm(BT.Sanitizer.summarizeExternal(proposed).map(function (line) { return line.text; }))) {
        approved = BT.Sanitizer.fingerprint(proposed);
      }
    }
    return BT.Util.withDocumentLock(function () {
      var spreadsheet = BT.Util.requireInstallationSpreadsheet();
      var plan = BT.Sanitizer.planPrivacy(spreadsheet);
      var external = BT.Sanitizer.planExternal(spreadsheet);
      var fixes = writable(external);
      if (approved !== null && BT.Sanitizer.fingerprint(fixes) !== approved) throw new Error("PRIVACY_PLAN_CHANGED");
      var applyExternal = approved !== null && fixes.length > 0;
      var changed = plan.reduce(function (sum, item) { return sum + item.changed; }, 0);
      var writes = plan.filter(function (item) { return item.changes.length; });
      var backup = writes.length || applyExternal ? BT.Backup.create(spreadsheet, "Privacy") : null;
      writes.forEach(function (item) { BT.Sanitizer.writeChanges(item.sheet, item.changes); });
      if (applyExternal) {
        var bySheet = [];
        fixes.forEach(function (finding) {
          var entry = bySheet.find(function (candidate) { return candidate.sheet === finding.sheet; });
          if (!entry) bySheet.push(entry = { sheet: finding.sheet, changes: [] });
          entry.changes.push({ row: finding.row, column: finding.column, value: finding.value });
        });
        bySheet.forEach(function (entry) { BT.Sanitizer.writeChanges(entry.sheet, entry.changes); });
      }
      if (writes.length && BT.Sanitizer.planPrivacy(spreadsheet).some(function (item) { return item.changes.length; })) throw new Error("PRIVACY_POST_WRITE_MISMATCH");
      if (applyExternal && writable(BT.Sanitizer.planExternal(spreadsheet)).length) throw new Error("PRIVACY_POST_WRITE_MISMATCH");
      var locations = plan.filter(function (item) { return item.changedRows.length; }).map(function (item) {
        return BT.Reporting.formatRows(item.name, item.changedRows);
      });
      var blocked = plan.filter(function (item) { return item.issue; }).map(function (item) {
        return { item: item.name, status: "BLOCKED", details: BT.Reporting.explain(item.issue), affectedRows: item.name + "-level" };
      });
      var outside = BT.Sanitizer.summarizeExternal(external).map(function (line) {
        return { item: "Privacy outside ledgers", status: line.manual ? "WARNING" : (applyExternal ? "REPAIRED" : "PENDING"),
          details: line.text, affectedRows: line.sheet };
      });
      var pending = outside.filter(function (row) { return row.status !== "REPAIRED"; }).length;
      BT.Reporting.show("Privacy Check", [{ item: "DEV ledger privacy", status: "PASS", details: "cells repaired=" + changed,
        affectedRows: locations.join("; ") || "No rows changed" }].concat(blocked, outside), {
        backup: backup, outcome: pending && !blocked.length ? "PARTIAL" : undefined,
        nextAction: pending ? "Run Privacy check again to approve the pending changes outside ledgers; correct formula-produced values manually." : undefined
      });
      return { status: blocked.length || pending ? "PARTIAL" : "PASS", repairedCells: changed, blocked: blocked.length,
        externalRepaired: applyExternal ? fixes.length : 0, pending: pending, backupId: backup ? backup.id : null };
    });
  }
};
