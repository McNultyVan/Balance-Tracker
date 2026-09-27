BT.Review = {
  safeValues: function (values) {
    var safe = {};
    Object.keys(values || {}).forEach(function (key) {
      if (BT.Sanitizer.isExcludedHeader(key)) return;
      var value = values[key];
      safe[key] = BT.Sanitizer.redact(String(value === null || value === undefined ? "" : value));
    });
    return safe;
  },

  // One sanitized JSON cell of business values; blank when the case carries none.
  valuesCell: function (values) {
    if (!values || !Object.keys(values).length) return "";
    var serialized = JSON.stringify(BT.Review.safeValues(values));
    if (serialized.length > 50000) throw new Error("REVIEW_VALUE_TOO_LONG");
    return serialized;
  },

  affectedRows: function (entry) {
    if (entry.affectedRows) return entry.affectedRows;
    var locations = [];
    if (entry.existingRow) locations.push(BT.Reporting.formatRows(entry.ledger || "Ledger", [Number(entry.existingRow)]));
    if (entry.sourceRow) locations.push(BT.Reporting.formatRows(entry.sourceFile ? "Source" : (entry.ledger || "Source"), [Number(entry.sourceRow)]));
    return locations.join("; ") || (entry.ledger ? entry.ledger + "-level" : "Operation-level");
  },

  descriptor: function (entry) {
    var sourceFile = BT.Util.sanitizeFileName(entry.sourceFile || "");
    if (sourceFile.length > 50000) throw new Error("REVIEW_VALUE_TOO_LONG");
    var operation = entry.operation || (entry.sourceFormat ? "Import" : "Workbook Health");
    var scopeKey = entry.scopeKey || entry.sourceHash || entry.ledger || operation;
    var item = entry.item || [entry.ledger, sourceFile].filter(Boolean).join(" / ") || operation;
    var issueCode = entry.issueCode || entry.reason || "REVIEW_REQUIRED";
    var affected = BT.Review.affectedRows(entry);
    var health = operation === "Workbook Health";
    return {
      operation: operation,
      scopeKey: String(scopeKey),
      item: item,
      issueCode: issueCode,
      affectedRows: affected,
      ledger: entry.ledger || (health ? String(scopeKey) : ""),
      sourceFormat: entry.sourceFormat || (health ? "historical workbook" : operation),
      summary: entry.summary || BT.Reporting.explain(issueCode),
      existingRow: entry.existingRow || (entry.sourceRow ? "" : affected),
      sourceFile: sourceFile,
      sourceRow: entry.sourceRow || "",
      existingValues: BT.Review.valuesCell(entry.existingValues),
      incomingValues: BT.Review.valuesCell(entry.incomingValues),
      identityBasis: entry.identityBasis || "",
      nextAction: entry.nextAction || "Inspect the affected records, correct the source or workbook, then rerun the responsible operation."
    };
  },

  caseKey: function (descriptor, occurrence) {
    return BT.Identity.hash(BT.Identity.stableStringify({
      operation: descriptor.operation, scopeKey: descriptor.scopeKey, item: descriptor.item,
      issueCode: descriptor.issueCode, affectedRows: descriptor.affectedRows, occurrence: occurrence
    }));
  },

  // Writes the 13-column Import review cases table. A case is identified by a deterministic key: an
  // OPEN case with that key is refreshed in place, a RESOLVED one moves on to the next occurrence,
  // and anything else is appended, so reruns never duplicate a case.
  upsert: function (entries, backup, installation) {
    if (!entries.length) return [];
    var spreadsheet = installation || BT.Util.requireInstallationSpreadsheet();
    var values = BT.Tables.values(spreadsheet, "review");
    var headers = values[0];
    var body = values.slice(1);
    var existingCount = body.length;
    var indexes = {};
    headers.forEach(function (header, index) { indexes[header] = index; });
    var stamp = BT.Util.utcTimestamp();
    var updates = [];
    var additions = [];
    var results = entries.map(function (entry) {
      var descriptor = BT.Review.descriptor(entry);
      for (var occurrence = 1; ; occurrence += 1) {
        var key = BT.Review.caseKey(descriptor, occurrence);
        var index = body.findIndex(function (row) { return row[indexes["Case Key"]] === key; });
        if (index === -1) {
          var added = [key, stamp, descriptor.ledger, descriptor.sourceFormat, descriptor.summary, descriptor.existingRow,
            descriptor.sourceFile, descriptor.sourceRow, descriptor.existingValues, descriptor.incomingValues,
            descriptor.identityBasis, descriptor.nextAction, "OPEN"];
          body.push(added);
          additions.push(added);
          return { created: true, key: key };
        }
        if (body[index][indexes.State] === "RESOLVED") continue;
        var updated = body[index].slice();
        updated[indexes.Reason] = descriptor.summary;
        updated[indexes["Existing Values"]] = descriptor.existingValues;
        updated[indexes["Incoming Values"]] = descriptor.incomingValues;
        updated[indexes["Identity Basis"]] = descriptor.identityBasis;
        updated[indexes["Next Action"]] = descriptor.nextAction;
        body[index] = updated;
        if (index < existingCount) updates.push({ index: index, values: updated });
        else additions[index - existingCount] = updated;
        return { created: false, key: key };
      }
    });
    BT.Tables.updateBodyRows(spreadsheet, "review", updates);
    BT.Tables.append(spreadsheet, "review", additions);
    if (additions.length) BT.Tables.enforceRetention(spreadsheet, "review", backup);
    return results;
  },

  append: function (entry, backup) {
    return BT.Review.upsert([entry], backup)[0];
  },

  // The Import review cases schema has no operation or scope columns, so covered cases are not
  // resolved automatically; the user closes a case by setting its State to RESOLVED.
  resolveMissing: function () {
    return 0;
  },

  recordFindings: function (operation, findings, backup) {
    var keys = [];
    var positions = [];
    var entries = [];
    (findings || []).forEach(function (finding, index) {
      if (["ERROR", "WARN"].indexOf(finding.severity) === -1) return;
      var affected = finding.rows && finding.rows.length ? BT.Reporting.formatRows(finding.sheet, finding.rows) : finding.scope;
      positions.push(index);
      entries.push({
        operation: operation, scopeKey: finding.sheet, item: finding.sheet + " / " + finding.code,
        issueCode: finding.code, affectedRows: affected,
        summary: BT.Reporting.explain(finding.code) + " " + finding.details,
        nextAction: "Inspect the affected rows or structure, correct the workbook, then rerun " + operation + "."
      });
    });
    BT.Review.upsert(entries, backup).forEach(function (result, index) { keys[positions[index]] = result.key; });
    return keys;
  },

  recordFile: function (filePlan, backup) {
    return BT.Review.recordFiles([filePlan], backup)[0];
  },

  // Records the cases of several file plans with one review-table upsert and returns each file's
  // distinct case keys, in file order.
  recordFiles: function (filePlans, backup, spreadsheet) {
    var entries = [];
    var ranges = filePlans.map(function (filePlan) {
      var start = entries.length;
      entries = entries.concat(BT.Review.fileEntries(filePlan));
      return [start, entries.length];
    });
    var results = BT.Review.upsert(entries, backup, spreadsheet);
    return ranges.map(function (range) {
      return Array.from(new Set(results.slice(range[0], range[1]).map(function (result) { return result.key; })));
    });
  },

  // The review-case entries one file plan needs: its rejection, then each row needing review.
  fileEntries: function (filePlan) {
    var entries = [];
    if (filePlan.status === "REJECTED") {
      var adapter = filePlan.adapter || {};
      entries.push({
        operation: "Import Analysis", scopeKey: filePlan.source.hash, ledger: adapter.destinationTab || "",
        sourceFormat: adapter.sourceFormatId || "", sourceFile: filePlan.source.safeName,
        item: [filePlan.source.safeName, adapter.destinationTab].filter(Boolean).join(" / "),
        issueCode: filePlan.reason || "IMPORT_REJECTED",
        affectedRows: filePlan.affectedRows || "Source file-level",
        summary: BT.Reporting.explain(filePlan.reason || "IMPORT_REJECTED"),
        nextAction: "Inspect the identified source row or file-level issue, correct the source or routing configuration, then rerun Import Analysis."
      });
    }
    (filePlan.classified || []).forEach(function (item) {
      if (["IDENTITY_CONFLICT", "WEAK_COLLISION_REVIEW", "AMBIGUOUS_IDENTICAL_ROW"].indexOf(item.status) === -1) return;
      var existing = item.existing || {};
      entries.push({
        operation: "Import Analysis", scopeKey: filePlan.source.hash,
        ledger: filePlan.adapter.destinationTab, sourceFormat: filePlan.adapter.sourceFormatId,
        reason: item.status, existingRow: existing.ledgerRow,
        sourceFile: filePlan.source.safeName, sourceHash: filePlan.source.hash,
        sourceRow: item.row.sourceRow, existingValues: existing.business || {},
        incomingValues: item.row.fields, identityBasis: item.row.identityBasis
      });
    });
    return entries;
  },

  openCount: function (installation) {
    var spreadsheet = installation || BT.Util.requireInstallationSpreadsheet();
    var sheet = spreadsheet.getSheetByName(BT.Config.statusSheet);
    if (!sheet) return 0;
    var values;
    try { values = BT.Tables.values(spreadsheet, "review"); } catch { return 0; }
    var state = values[0].indexOf("State");
    return values.slice(1).filter(function (row) { return row[state] === "OPEN"; }).length;
  }
};

BT.DuplicateLedger = {
  // Differing values as the duplicate table records them: text redacted, account fields to their
  // last four. Applying it to its own output changes nothing.
  safeDifferences: function (differences) {
    var reason = {};
    Object.keys(differences || {}).forEach(function (field) {
      var difference = differences[field];
      var protect = field === "account_last4" ? BT.Sanitizer.accountTail : BT.Sanitizer.redact;
      reason[field] = { old: protect(String(difference.old === null || difference.old === undefined ? "" : difference.old)),
        incoming: protect(String(difference.incoming === null || difference.incoming === undefined ? "" : difference.incoming)) };
    });
    return reason;
  },

  headers: function () {
    var fields = [];
    BT.SourceRegistry.all().forEach(function (adapter) {
      adapter.fields.forEach(function (field) { if (fields.indexOf(field) === -1) fields.push(field); });
    });
    return ["Import Date", "Import Source Path", "Destination Sheet", "Destination Table", "Source Row", "Existing Row", "Differing Values"].concat(fields);
  },

  ensure: function (spreadsheet) {
    var sheet = spreadsheet.getSheetByName(BT.Config.duplicateSheet);
    var headers = BT.DuplicateLedger.headers();
    if (!sheet) {
      sheet = spreadsheet.insertSheet(BT.Config.duplicateSheet);
      if (sheet.getMaxColumns() < headers.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
      sheet.getRange(1, 1, 3, headers.length).setValues([
        ["Kept duplicate candidates"].concat(headers.slice(1).map(function () { return ""; })),
        headers.map(function () { return ""; }), headers
      ]);
      sheet.getRange(1, 1, 3, headers.length).setFontWeight("bold");
      sheet.setFrozenRows(3);
    } else if (!BT.Tables.locateHeader(sheet, BT.Tables.definition("duplicates"))) {
      throw new Error("DUPLICATE_TABLE_SCHEMA_MISMATCH");
    }
    return sheet;
  },

  append: function (filePlan, backup, installation) {
    var overlaps = filePlan.keptOverlaps || [];
    if (!overlaps.length) return 0;
    var spreadsheet = installation || BT.Util.requireInstallationSpreadsheet();
    BT.DuplicateLedger.ensure(spreadsheet);
    var headers = BT.DuplicateLedger.headers();
    var title = filePlan.inspection.sheet.getRange(1, 1, 1, 1).getValues()[0][0];
    var values = overlaps.map(function (item) {
      var reason = BT.DuplicateLedger.safeDifferences(item.differences);
      var metadata = [item.row.importedAt, "Inbox/" + filePlan.source.safeName, filePlan.adapter.destinationTab,
        title || filePlan.adapter.destinationTab, item.row.sourceRow, item.existing.ledgerRow || "planned", JSON.stringify(reason)];
      return metadata.concat(headers.slice(metadata.length).map(function (field) {
        if (!Object.hasOwn(item.row.fields, field)) return "";
        var value = item.row.fields[field];
        if (field === "account_last4") return BT.Sanitizer.accountTail(value);
        return typeof value === "string" ? BT.Sanitizer.redact(value) : value;
      }));
    });
    BT.Tables.append(spreadsheet, "duplicates", values);
    BT.Tables.enforceRetention(spreadsheet, "duplicates", backup);
    return values.length;
  }
};
