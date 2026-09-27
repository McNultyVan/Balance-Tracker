BT.LedgerWriter = {
  // options.metadata is an optional Sheets metadata snapshot shared by a read-only pass.
  inspect: function (spreadsheet, adapter, options) {
    var sheet = spreadsheet.getSheetByName(adapter.destinationTab);
    if (!sheet) throw new Error("TARGET_SHEET_MISSING");
    var headerRow = BT.Schema.ledgerHeaderRow(sheet, adapter.accountId);
    var region = BT.Tables.ledgerRegion(spreadsheet, sheet, headerRow, adapter.accountId, options && Object.hasOwn(options, "metadata") ? { metadata: options.metadata } : {});
    if (region.issue) throw new Error(region.issue + ": " + adapter.destinationTab);
    var headers = region.headers;
    if (new Set(headers.filter(Boolean)).size !== headers.filter(Boolean).length) throw new Error("DUPLICATE_DESTINATION_HEADER");
    var required = adapter.fields.map(function (field) { return BT.Schema.destinationHeader(adapter, field); });
    var missingBusiness = required.filter(function (header) { return headers.indexOf(header) === -1; });
    var missingAudit = BT.Schema.auditFields.filter(function (header) { return headers.indexOf(header) === -1; });
    var known = BT.Schema.recognizedHeadersForAccount(adapter.accountId).concat(["Notes"]);
    var unknownNonempty = headers.filter(function (header, column) {
      return header && known.indexOf(header) === -1 && region.body.some(function (row) { return row[column] !== ""; });
    });
    return { spreadsheet: spreadsheet, sheet: sheet, adapter: adapter, region: region, headerRow: headerRow, headers: headers, missingBusiness: missingBusiness, missingAudit: missingAudit, unknownNonempty: unknownNonempty };
  },

  // Identity for existing rows is recomputed in memory from business columns, using whichever
  // registered adapter(s) this sheet's account supports, rather than read from persisted audit
  // metadata. This lets a populated ledger dedupe correctly whether or not it carries the 9 audit
  // columns from an earlier Setup/Import. A row that can't be scored under any candidate adapter
  // (an unexpected shape, or a value that defeats identity computation) degrades to "unmatched"
  // rather than blocking Import for the rest of the ledger.
  //
  // Candidates are scored by classification alone. The chosen one is hashed only for its Record ID,
  // which Import needs to keep incoming Record IDs collision-free; no Payload Hash is computed, since
  // rows with business fields are compared field by field.
  //
  // A caller passing a diagnostics array receives one { ledgerRow, code } entry per skipped row: the
  // physical row and a generic issue code only, never a value.
  existingIdentity: function (inspection, diagnostics) {
    if (inspection.missingBusiness.length) throw new Error("TARGET_SCHEMA_MISMATCH");
    if (inspection.unknownNonempty.length) throw new Error("UNKNOWN_DESTINATION_COLUMN");
    var headers = inspection.headers;
    var accountId = inspection.adapter && inspection.adapter.accountId;
    var sheetName = inspection.sheet.getName();
    var byAccount = BT.SourceRegistry.all().filter(function (adapter) {
      return accountId ? adapter.accountId === accountId : adapter.destinationTab === sheetName;
    });
    var adapters = byAccount.filter(function (adapter) {
      return adapter.fields.every(function (field) {
        return BT.Schema.aliasesForField(adapter, field).some(function (alias) { return headers.indexOf(alias) !== -1; });
      });
    });
    if (!adapters.length) adapters = byAccount;
    var sharedFields = adapters[0].fields.filter(function (field) {
      return adapters.every(function (adapter) { return adapter.fields.indexOf(field) !== -1; });
    });
    var sharedAdapter = Object.assign({}, adapters[0], {
      fields: sharedFields, strongIdFields: [], mediumIdPattern: null, weakFields: sharedFields, payloadFields: sharedFields
    });
    var rawFields = function (adapter, row) {
      var fields = {};
      adapter.fields.forEach(function (field) {
        var header = BT.Schema.aliasesForField(adapter, field).find(function (alias) { return headers.indexOf(alias) !== -1; });
        if (header) fields[field] = row[headers.indexOf(header)];
      });
      return fields;
    };
    var seen = {};
    var results = [];
    inspection.region.body.forEach(function (row, index) {
      if (row.every(function (value) { return value === ""; })) return;
      var business = {};
      headers.forEach(function (header, column) {
        if (BT.Schema.auditFields.indexOf(header) === -1 && header) business[header] = row[column];
      });
      try {
        var candidate;
        if (adapters.length === 1) {
          candidate = { adapter: adapters[0], fields: rawFields(adapters[0], row) };
        } else {
          var scored = adapters.map(function (adapter) {
            var fields = rawFields(adapter, row);
            return { adapter: adapter, fields: fields, confidence: BT.Identity.classify(adapter, fields).confidence };
          });
          var strong = scored.filter(function (entry) { return entry.confidence !== "WEAK"; });
          // A row strong under several formats keeps the one whose strong ID fields strictly contain
          // every other's, so a narrower format fitting the same ledger never changes the identity
          // of rows the wider format wrote.
          var widest = strong.filter(function (entry) {
            return strong.every(function (other) {
              return other === entry || (other.adapter.strongIdFields.every(function (field) { return entry.adapter.strongIdFields.indexOf(field) !== -1; }) &&
                entry.adapter.strongIdFields.length > other.adapter.strongIdFields.length);
            });
          });
          if (strong.length > 1 && widest.length === 1) strong = widest;
          candidate = strong.length === 1 ? strong[0] : { adapter: sharedAdapter, fields: rawFields(sharedAdapter, row) };
        }
        var classification = BT.Identity.classify(candidate.adapter, candidate.fields);
        var base = BT.Identity.baseFingerprint(candidate.adapter, candidate.fields, classification);
        var occurrence = 1;
        if (classification.confidence === "WEAK") {
          seen[base] = (seen[base] || 0) + 1;
          occurrence = seen[base];
        }
        results.push({ recordId: BT.Identity.recordId(base, classification.confidence, occurrence), identityBasis: classification.basisKeys.join(" + "),
          identityKeys: classification.basisKeys, identityConfidence: classification.confidence, identityToken: classification.token,
          weakKeys: candidate.adapter.weakFields, ledgerRow: index + inspection.headerRow + 1, business: business, fields: candidate.fields });
      } catch (error) {
        // A row that can't be scored under any candidate adapter degrades to unmatched instead of
        // blocking Import for the rest of the ledger; the caller may report it.
        if (diagnostics) diagnostics.push({ ledgerRow: index + inspection.headerRow + 1, code: BT.Util.safeError(error) });
      }
    });
    return results;
  },

  rowValues: function (headers, record) {
    var audit = {
      "Record ID": record.recordId,
      "Payload Hash": record.payloadHash,
      "Identity Basis": record.identityBasis,
      "Identity Confidence": record.identityConfidence,
      "Identity Occurrence": record.identityOccurrence,
      "Source File Hash": record.sourceFileHash,
      "Source File Name": record.sourceFileName,
      "Source Row": record.sourceRow,
      "Imported At": record.importedAt
    };
    return headers.map(function (header) {
      if (Object.hasOwn(audit, header)) return audit[header];
      var field = BT.Schema.fieldForHeader(record.adapter, header);
      return field ? record.fields[field] : "";
    });
  },

  // Rows go directly after the last data row inside the ledger table. A table with trailing blank
  // body rows (common in user-created ledgers) already covers them; it is extended downward only if
  // the write runs past it, and only over rows that are blank. Columns are never added.
  append: function (inspection, records) {
    var region = inspection.region;
    var sheet = inspection.sheet;
    var beforeLastRow = region.lastDataRow;
    if (!records.length) return { startRow: null, count: 0, beforeLastRow: beforeLastRow, afterLastRow: beforeLastRow };
    var startRow = beforeLastRow + 1;
    var values = records.map(function (record) { return BT.LedgerWriter.rowValues(inspection.headers, record); });
    var lastWritten = startRow + values.length - 1;
    var table = region.table && typeof Sheets !== "undefined" ? region.table : null;
    var grows = table && lastWritten > region.tableLastRow;
    if (grows) {
      var width = Math.min(inspection.headers.length + 1, sheet.getMaxColumns());
      var below = sheet.getRange(region.tableLastRow + 1, 1, lastWritten - region.tableLastRow, width).getValues();
      if (!below.every(BT.Tables.isBlankRow)) throw new Error("ADJACENT_LEDGER_CONTENT: " + sheet.getName());
      if (sheet.getMaxRows() < lastWritten) sheet.insertRowsAfter(sheet.getMaxRows(), lastWritten - sheet.getMaxRows());
    }
    sheet.getRange(startRow, 1, values.length, inspection.headers.length).setValues(values);
    if (grows) {
      SpreadsheetApp.flush();
      Sheets.Spreadsheets.batchUpdate({ requests: [{ updateTable: {
        table: { tableId: table.tableId, range: Object.assign({}, table.range, { endRowIndex: lastWritten }) }, fields: "range"
      } }] }, inspection.spreadsheet.getId());
    }
    return { startRow: startRow, count: values.length, beforeLastRow: beforeLastRow, afterLastRow: lastWritten };
  },

  // Verifies exactly the rows just written, never the ledger's history: the written range reads back
  // as that many filled rows, their Record ID and Payload Hash (where the ledger has those columns)
  // match, no written account or routing number keeps more than four digits, and a table that had to
  // grow is still the same table and now covers the last written row. Returns the inspection advanced
  // in memory past the written rows, so a later write to this ledger in the same Import starts below
  // them without rereading the ledger. Historical health and privacy are the audit operations' job.
  verify: function (inspection, write, records) {
    if (!write.count) return inspection;
    var headers = inspection.headers;
    var values = inspection.sheet.getRange(write.startRow, 1, write.count, headers.length).getValues();
    if (values.length !== write.count || values.some(BT.Tables.isBlankRow)) throw new Error("POST_WRITE_ROW_COUNT_MISMATCH");
    var recordColumn = headers.indexOf("Record ID");
    var payloadColumn = headers.indexOf("Payload Hash");
    var hasAuditColumns = recordColumn !== -1 && payloadColumn !== -1;
    var exposing = headers.map(function (header, column) { return /account number|routing number/i.test(header) ? column : -1; })
      .filter(function (column) { return column !== -1; });
    records.forEach(function (record, index) {
      if (hasAuditColumns && (values[index][recordColumn] !== record.recordId || values[index][payloadColumn] !== record.payloadHash)) {
        throw new Error("POST_WRITE_VERIFICATION_FAILED");
      }
      if (record.fields.account_last4 && String(record.fields.account_last4).replace(/\D/g, "").length > 4) {
        throw new Error("POST_WRITE_PRIVACY_FAILURE");
      }
      if (exposing.some(function (column) { return String(values[index][column] || "").replace(/\D/g, "").length > 4; })) {
        throw new Error("POST_WRITE_PRIVACY_FAILURE");
      }
    });
    var region = inspection.region;
    var table = region.table;
    var tableLastRow = Math.max(region.tableLastRow, write.afterLastRow);
    if (table && typeof Sheets !== "undefined" && write.afterLastRow > region.tableLastRow) {
      table = BT.Tables.ledgerCandidate(BT.Tables.metadata(inspection.spreadsheet), inspection.sheet, inspection.headerRow, inspection.adapter.accountId);
      if (!table || table.tableId !== region.table.tableId || table.range.endRowIndex < write.afterLastRow) throw new Error("POST_WRITE_ROW_COUNT_MISMATCH");
      tableLastRow = table.range.endRowIndex;
    }
    return Object.assign({}, inspection, { region: Object.assign({}, region, {
      table: table, lastDataRow: write.afterLastRow, tableLastRow: tableLastRow, populated: true
    }) });
  },

  dataThrough: function (inspection, adapter) {
    var header = BT.Schema.destinationHeader(adapter, adapter.dataThroughField);
    var column = inspection.headers.indexOf(header);
    if (column === -1) return null;
    // A ledger inspection reads its table body; the whole-sheet read remains only for the legacy DEV
    // Setup, which titles an untabled row-1 ledger.
    var rows = inspection.region ? inspection.region.body.map(function (row) { return [row[column]]; }) : null;
    if (!rows) {
      var headerRow = inspection.headerRow || BT.Schema.ledgerHeaderRow(inspection.sheet);
      var bodyRows = inspection.sheet.getLastRow() - headerRow;
      if (bodyRows <= 0) return null;
      rows = inspection.sheet.getRange(headerRow + 1, column + 1, bodyRows, 1).getValues();
    }
    return BT.Adapters.latestDate(rows.map(function (row) {
      try {
        return row[0] === "" ? null : BT.Adapters.parseDate(row[0]);
      } catch {
        return null;
      }
    }));
  },

};
