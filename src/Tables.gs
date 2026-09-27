BT.Tables = {
  historyHeaders: Object.freeze(["Time", "Action", "Outcome", "Summary", "Next Action", "Backup"]),
  reviewHeaders: Object.freeze(["Case Key", "Detected At", "Ledger", "Source Format", "Reason", "Existing Row", "Source File", "Source Row", "Existing Values", "Incoming Values", "Identity Basis", "Next Action", "State"]),

  definitions: function () {
    return {
      history: { sheetName: BT.Config.statusSheet, name: "Action history", title: "Action history", startColumn: 7, headers: BT.Tables.historyHeaders, retention: BT.Config.historyRetention, timestampHeader: "Time" },
      review: { sheetName: BT.Config.statusSheet, name: "Import review cases", title: "Import review cases", startColumn: 14, headers: BT.Tables.reviewHeaders, retention: BT.Config.dataRetention, timestampHeader: "Detected At" },
      // The audit log is plain hidden sheet content (DEV layout), addressed structurally, not a native table.
      log: { sheetName: BT.Config.statusSheet, name: "Audit log", title: "Audit log", startColumn: 28, headers: BT.Setup.logHeaders, retention: BT.Config.dataRetention, timestampHeader: "Timestamp", nativeTable: false },
      accounts: { sheetName: BT.Config.configSheet, name: "Accounts", title: BT.Setup.configSections.accounts, startColumn: 1, headers: BT.Setup.accountHeaders },
      sourceFormats: { sheetName: BT.Config.configSheet, name: "Source Formats", title: BT.Setup.configSections.sourceFormats, startColumn: 7, headers: BT.Setup.sourceFormatHeaders },
      rules: { sheetName: BT.Config.configSheet, name: "Detection Rules", title: BT.Setup.configSections.rules, startColumn: 15, headers: BT.Setup.ruleHeaders },
      guide: { sheetName: BT.Config.configSheet, name: "Column Guide", title: "Column Guide", startColumn: 21, headers: ["Column", "Purpose"] },
      headerAliases: { sheetName: BT.Config.configSheet, name: "Header Aliases", title: BT.Setup.configSections.headerAliases, startColumn: 25, headers: BT.Setup.headerAliasHeaders },
      duplicates: { sheetName: BT.Config.duplicateSheet, name: "Kept duplicate candidates", title: "Kept duplicate candidates", startColumn: 1, headers: BT.DuplicateLedger.headers(), retention: BT.Config.dataRetention, timestampHeader: "Import Date" }
    };
  },

  definition: function (key) {
    var definition = BT.Tables.definitions()[key];
    if (!definition) throw new Error("UNKNOWN_PROJECT_TABLE");
    return definition;
  },

  metadata: function (spreadsheet) {
    if (typeof Sheets === "undefined" || !Sheets.Spreadsheets || !Sheets.Spreadsheets.get) return null;
    return Sheets.Spreadsheets.get(spreadsheet.getId(), {
      fields: "sheets(properties(sheetId,title),tables(tableId,name,range,columnProperties))"
    });
  },

  ledgerTableName: function (accountId) {
    return "BT_" + String(accountId).replace(/[^A-Za-z0-9_]/g, "_") + "_Ledger";
  },

  // Only one native table can start at a given cell, so a ledger's table is identified by its
  // position on the sheet, never by its name: a pre-existing, user-created table (any name) at the
  // header cell is the ledger's table. More than one table claiming that cell fails closed.
  ledgerCandidate: function (metadata, sheet, headerRow, accountId) {
    var sheetMetadata = (metadata && metadata.sheets || []).find(function (entry) {
      return entry.properties && entry.properties.sheetId === sheet.getSheetId();
    });
    var candidates = (sheetMetadata && sheetMetadata.tables || []).filter(function (table) {
      var range = table.range || {};
      return range.startRowIndex === headerRow - 1 && range.startColumnIndex === 0;
    });
    if (candidates.length > 1) throw new Error("AMBIGUOUS_LEDGER_TABLE: " + accountId);
    return candidates[0] || null;
  },

  ledgerTableCurrent: function (table, headers, lastRow) {
    if (!table) return false;
    var columns = (table.columnProperties || []).map(function (column) { return column.columnName; });
    return table.range.endColumnIndex === headers.length && table.range.endRowIndex >= lastRow &&
      columns.join("\u001f") === headers.join("\u001f");
  },

  isBlankRow: function (row) {
    return row.every(function (value) { return value === ""; });
  },

  // A ledger is exactly its native table: the table anchored at the header cell bounds every read,
  // never the sheet's last row or column. A nonblank cell touching the table's right or bottom edge
  // is ambiguous (ADJACENT_LEDGER_CONTENT); content separated by a blank column or row is not ledger
  // content and is ignored. Without a table the ledger is NATIVE_TABLE_REQUIRED, read across its
  // header row only to judge whether it is populated. Without the Advanced Sheets service (local
  // tests only) there is no metadata, so the same header-row read is used with no issue.
  ledgerRegion: function (spreadsheet, sheet, headerRow, accountId, options) {
    var settings = options || {};
    // A caller holding a metadata snapshot for a read-only pass passes it (even null) as settings.metadata.
    var metadata = Object.hasOwn(settings, "metadata") ? settings.metadata : BT.Tables.metadata(spreadsheet);
    var table = metadata ? BT.Tables.ledgerCandidate(metadata, sheet, headerRow, accountId) : null;
    var width;
    var height;
    var issue = null;
    if (table) {
      width = table.range.endColumnIndex;
      height = table.range.endRowIndex - headerRow;
      var right = width < sheet.getMaxColumns() ? sheet.getRange(headerRow, width + 1, height + 1, 1).getValues().map(function (row) { return row[0]; }) : [];
      var below = table.range.endRowIndex < sheet.getMaxRows() ? sheet.getRange(table.range.endRowIndex + 1, 1, 1, width).getValues()[0] : [];
      if (!BT.Tables.isBlankRow(right) || !BT.Tables.isBlankRow(below)) issue = "ADJACENT_LEDGER_CONTENT";
    } else {
      var cells = sheet.getRange(headerRow, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
      width = 1;
      cells.forEach(function (value, index) { if (value !== "") width = index + 1; });
      height = Math.max(0, sheet.getLastRow() - headerRow);
      if (metadata) issue = "NATIVE_TABLE_REQUIRED";
    }
    var range = sheet.getRange(headerRow, 1, height + 1, width);
    var values = range.getValues();
    var body = values.slice(1);
    var lastDataRow = headerRow;
    body.forEach(function (row, index) { if (!BT.Tables.isBlankRow(row)) lastDataRow = headerRow + 1 + index; });
    return { sheet: sheet, table: table, headerRow: headerRow, lastColumn: width, tableLastRow: headerRow + height,
      headers: values[0].map(function (value) { return String(value).trim(); }), body: body,
      formulas: settings.formulas ? range.getFormulas().slice(1) : null,
      lastDataRow: lastDataRow, populated: lastDataRow > headerRow, issue: issue };
  },

  // Adopts, extends, or creates the ledger's native table so it spans every header column and data
  // row, in one API call, then verifies the table and its header cells. An adopted table keeps its
  // name and its existing column properties (types, validation); appended columns carry names only.
  ensureLedgerTable: function (spreadsheet, accountId, sheet, headers, headerRow, lastRow) {
    if (typeof Sheets === "undefined") throw new Error("ADVANCED_SHEETS_REQUIRED");
    var metadata = BT.Tables.metadata(spreadsheet);
    var existing = BT.Tables.ledgerCandidate(metadata, sheet, headerRow, accountId);
    var endRowIndex = Math.max(lastRow, headerRow + 1, existing ? existing.range.endRowIndex : 0);
    if (BT.Tables.ledgerTableCurrent(existing, headers, lastRow)) return existing;
    var range = { sheetId: sheet.getSheetId(), startRowIndex: headerRow - 1, endRowIndex: endRowIndex, startColumnIndex: 0, endColumnIndex: headers.length };
    var tableId;
    if (existing) {
      var kept = {};
      (existing.columnProperties || []).forEach(function (column) { kept[column.columnIndex || 0] = column; });
      var columnProperties = headers.map(function (header, index) {
        return Object.assign({}, kept[index] || {}, { columnIndex: index, columnName: header });
      });
      Sheets.Spreadsheets.batchUpdate({ requests: [{ updateTable: {
        table: { tableId: existing.tableId, range: range, columnProperties: columnProperties }, fields: "range,columnProperties"
      } }] }, spreadsheet.getId());
      tableId = existing.tableId;
    } else {
      var taken = {};
      (metadata.sheets || []).forEach(function (entry) { (entry.tables || []).forEach(function (table) { taken[table.name] = true; }); });
      var name = BT.Tables.ledgerTableName(accountId);
      for (var suffix = 2; taken[name]; suffix += 1) name = BT.Tables.ledgerTableName(accountId) + "_" + suffix;
      var response = Sheets.Spreadsheets.batchUpdate({ requests: [{ addTable: { table: {
        name: name, range: range,
        columnProperties: headers.map(function (header, index) { return { columnIndex: index, columnName: header }; })
      } } }] }, spreadsheet.getId());
      var reply = response && response.replies && response.replies[0] && response.replies[0].addTable;
      tableId = reply && reply.table ? reply.table.tableId : null;
    }
    var verified = BT.Tables.ledgerCandidate(BT.Tables.metadata(spreadsheet), sheet, headerRow, accountId);
    if (!verified || (tableId && verified.tableId !== tableId) || !BT.Tables.ledgerTableCurrent(verified, headers, lastRow)) {
      throw new Error("LEDGER_TABLE_VERIFY_FAILED: " + accountId);
    }
    var cells = sheet.getRange(headerRow, 1, 1, headers.length).getValues()[0].map(function (value) { return String(value).trim(); });
    if (cells.join("\u001f") !== headers.join("\u001f")) throw new Error("LEDGER_HEADER_VERIFY_FAILED: " + accountId);
    return verified;
  },

  nativeCandidates: function (spreadsheet, definition) {
    var metadata = BT.Tables.metadata(spreadsheet);
    if (!metadata) return [];
    var sheet = (metadata.sheets || []).find(function (entry) { return entry.properties && entry.properties.title === definition.sheetName; });
    if (!sheet) return [];
    return (sheet.tables || []).filter(function (table) {
      var range = table.range || {};
      return range.startColumnIndex === definition.startColumn - 1 && range.endColumnIndex - range.startColumnIndex === definition.headers.length;
    });
  },

  rangeValues: function (spreadsheet, table) {
    var range = table.range;
    var sheet = table.sheetName ? spreadsheet.getSheetByName(table.sheetName) :
      spreadsheet.getSheets().find(function (entry) { return entry.getSheetId && entry.getSheetId() === range.sheetId; });
    if (!sheet) return [];
    var rows = Math.max(1, range.endRowIndex - range.startRowIndex);
    return sheet.getRange(range.startRowIndex + 1, range.startColumnIndex + 1, rows, range.endColumnIndex - range.startColumnIndex).getValues();
  },

  native: function (spreadsheet, key, optional) {
    var definition = BT.Tables.definition(key);
    if (definition.nativeTable === false) {
      if (!optional) throw new Error("PROJECT_TABLE_MISSING: " + definition.name);
      return null;
    }
    var matches = BT.Tables.nativeCandidates(spreadsheet, definition).filter(function (table) {
      var values = BT.Tables.rangeValues(spreadsheet, table);
      return values.length && values[0].map(String).join("\u001f") === definition.headers.join("\u001f");
    });
    if (matches.length > 1) throw new Error("AMBIGUOUS_PROJECT_TABLE: " + definition.name);
    if (!matches.length && !optional) throw new Error("PROJECT_TABLE_MISSING: " + definition.name);
    return matches[0] || null;
  },

  locateHeader: function (sheet, definition) {
    var rowCount = Math.min(Math.max(1, sheet.getLastRow()), 20);
    var values = sheet.getRange(1, definition.startColumn, rowCount, definition.headers.length).getValues();
    var expected = definition.headers.join("\u001f");
    var index = values.findIndex(function (row) { return row.map(String).join("\u001f") === expected; });
    return index === -1 ? null : index + 1;
  },

  structural: function (spreadsheet, key, optional) {
    var definition = BT.Tables.definition(key);
    var sheet = spreadsheet.getSheetByName(definition.sheetName);
    if (!sheet) {
      if (optional) return null;
      throw new Error("PROJECT_TABLE_SHEET_MISSING: " + definition.sheetName);
    }
    var headerRow = BT.Tables.locateHeader(sheet, definition);
    if (!headerRow) {
      if (optional) return null;
      throw new Error("PROJECT_TABLE_MISSING: " + definition.name);
    }
    var lastRow = headerRow;
    if (sheet.getLastRow() > headerRow) {
      var keys = sheet.getRange(headerRow + 1, definition.startColumn, sheet.getLastRow() - headerRow, 1).getValues();
      for (var index = 0; index < keys.length; index += 1) {
        if (keys[index][0] === "") break;
        lastRow = headerRow + index + 1;
      }
    }
    return { fallback: true, sheetName: definition.sheetName, range: { sheetId: sheet.getSheetId ? sheet.getSheetId() : null, startRowIndex: headerRow - 1, endRowIndex: lastRow, startColumnIndex: definition.startColumn - 1, endColumnIndex: definition.startColumn - 1 + definition.headers.length } };
  },

  get: function (spreadsheet, key, optional) {
    var native = BT.Tables.native(spreadsheet, key, true);
    if (native) return native;
    return BT.Tables.structural(spreadsheet, key, optional);
  },

  values: function (spreadsheet, key) {
    var table = BT.Tables.get(spreadsheet, key);
    return BT.Tables.rangeValues(spreadsheet, table);
  },

  cellValue: function (value) {
    if (value === null || value === undefined || value === "") return {};
    if (typeof value === "boolean") return { userEnteredValue: { boolValue: value } };
    if (typeof value === "number") return { userEnteredValue: { numberValue: value } };
    if (Object.prototype.toString.call(value) === "[object Date]") {
      return { userEnteredValue: { stringValue: Utilities.formatDate(value, "Etc/UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'") } };
    }
    return { userEnteredValue: { stringValue: String(value) } };
  },

  // A project table is written only after proving it is where its definition says: on the expected
  // sheet, at the expected column and width, under the expected header cells.
  assertTarget: function (sheet, definition, table) {
    var range = table.range || {};
    var header = sheet ? sheet.getRange(range.startRowIndex + 1, definition.startColumn, 1, definition.headers.length).getValues()[0].map(String) : [];
    if (!sheet || range.sheetId !== sheet.getSheetId() || range.startColumnIndex !== definition.startColumn - 1 ||
      range.endColumnIndex - range.startColumnIndex !== definition.headers.length || header.join("\u001f") !== definition.headers.join("\u001f")) {
      throw new Error("PROJECT_TABLE_TARGET_MISMATCH: " + definition.name);
    }
  },

  // Appends to an application-owned table by explicit sheet ID and cell range. An appendCells by
  // table ID alone defaults to sheet ID 0, which on a real workbook can be a ledger.
  append: function (spreadsheet, key, rows) {
    if (!rows.length) return 0;
    var definition = BT.Tables.definition(key);
    var sheet = spreadsheet.getSheetByName(definition.sheetName);
    var table = BT.Tables.get(spreadsheet, key);
    BT.Tables.assertTarget(sheet, definition, table);
    if (!table.tableId || typeof Sheets === "undefined") {
      sheet.getRange(table.range.endRowIndex + 1, definition.startColumn, rows.length, definition.headers.length).setValues(rows);
      return rows.length;
    }
    // Blank body rows at the end of the table (an empty table always has one) are filled first,
    // so records never land after a gap; the table grows only by the rows that don't fit.
    var current = BT.Tables.rangeValues(spreadsheet, table);
    var used = current.length;
    while (used > 1 && current[used - 1].every(function (value) { return value === ""; })) used -= 1;
    var startRowIndex = table.range.startRowIndex + used;
    var endRowIndex = startRowIndex + rows.length;
    var grows = endRowIndex > table.range.endRowIndex;
    if (sheet.getMaxRows() < endRowIndex) {
      sheet.insertRowsAfter(sheet.getMaxRows(), endRowIndex - sheet.getMaxRows());
      SpreadsheetApp.flush();
    }
    var requests = [];
    if (grows) {
      requests.push({ updateTable: { table: { tableId: table.tableId, range: Object.assign({}, table.range, { endRowIndex: endRowIndex }) }, fields: "range" } });
    }
    requests.push({ updateCells: {
      range: { sheetId: table.range.sheetId, startRowIndex: startRowIndex, endRowIndex: endRowIndex,
        startColumnIndex: table.range.startColumnIndex, endColumnIndex: table.range.endColumnIndex },
      rows: rows.map(function (row) { return { values: row.map(BT.Tables.cellValue) }; }), fields: "userEnteredValue"
    } });
    Sheets.Spreadsheets.batchUpdate({ requests: requests }, spreadsheet.getId());
    if (grows) {
      var verified = BT.Tables.native(spreadsheet, key, true);
      if (!verified || verified.tableId !== table.tableId || verified.range.endRowIndex < endRowIndex) {
        throw new Error("PROJECT_TABLE_VERIFY_FAILED: " + definition.name);
      }
    }
    return rows.length;
  },

  updateBodyRow: function (spreadsheet, key, bodyIndex, values) {
    return BT.Tables.updateBodyRows(spreadsheet, key, [{ index: bodyIndex, values: values }]);
  },

  updateBodyRows: function (spreadsheet, key, updates) {
    if (!updates.length) return 0;
    var definition = BT.Tables.definition(key);
    var table = BT.Tables.get(spreadsheet, key);
    if (typeof Sheets !== "undefined") {
      var requests = updates.map(function (update) {
        var startRow = table.range.startRowIndex + 1 + update.index;
        return { updateCells: {
          range: { sheetId: table.range.sheetId, startRowIndex: startRow, endRowIndex: startRow + 1,
            startColumnIndex: table.range.startColumnIndex, endColumnIndex: table.range.endColumnIndex },
          rows: [{ values: update.values.map(BT.Tables.cellValue) }], fields: "userEnteredValue"
        } };
      });
      Sheets.Spreadsheets.batchUpdate({ requests: requests }, spreadsheet.getId());
    } else {
      var sheet = spreadsheet.getSheetByName(definition.sheetName);
      updates.forEach(function (update) {
        sheet.getRange(table.range.startRowIndex + 2 + update.index, definition.startColumn, 1, definition.headers.length).setValues([update.values]);
      });
    }
    return updates.length;
  },

  ensure: function (spreadsheet, key) {
    var existing = BT.Tables.native(spreadsheet, key, true);
    if (existing) return existing;
    var definition = BT.Tables.definition(key);
    var structural = BT.Tables.structural(spreadsheet, key);
    if (typeof Sheets === "undefined" || definition.nativeTable === false) return structural;
    // An empty project table always covers its header plus one blank body row, never the header
    // alone. structural() itself stays header-bounded: its plain-range append writes below it.
    var range = Object.assign({}, structural.range, {
      endRowIndex: Math.max(structural.range.endRowIndex, structural.range.startRowIndex + 2)
    });
    // Name and range only: Sheets names the columns from the header cells already in place.
    Sheets.Spreadsheets.batchUpdate({ requests: [{ addTable: { table: { name: definition.name, range: range } } }] }, spreadsheet.getId());
    return BT.Tables.native(spreadsheet, key);
  },

  deleteBodyRows: function (spreadsheet, key, bodyIndexes) {
    if (!bodyIndexes.length) return 0;
    var table = BT.Tables.get(spreadsheet, key);
    var requests = bodyIndexes.slice().sort(function (left, right) { return right - left; }).map(function (bodyIndex) {
      var row = table.range.startRowIndex + 1 + bodyIndex;
      return { deleteRange: { range: {
        sheetId: table.range.sheetId,
        startRowIndex: row,
        endRowIndex: row + 1,
        startColumnIndex: table.range.startColumnIndex,
        endColumnIndex: table.range.endColumnIndex
      }, shiftDimension: "ROWS" } };
    });
    if (typeof Sheets !== "undefined") {
      Sheets.Spreadsheets.batchUpdate({ requests: requests }, spreadsheet.getId());
      return requests.length;
    }
    var definition = BT.Tables.definition(key);
    var sheet = spreadsheet.getSheetByName(definition.sheetName);
    if (sheet.values) {
      bodyIndexes.slice().sort(function (left, right) { return right - left; }).forEach(function (bodyIndex) {
        var physical = table.range.startRowIndex + 1 + bodyIndex;
        sheet.values.splice(physical, 1);
      });
    }
    return requests.length;
  },

  retentionPlan: function (key, values) {
    var definition = BT.Tables.definition(key);
    if (!definition.retention || values.length <= definition.retention + 1) return { deleteIndexes: [], blocked: false };
    var headers = values[0].map(String);
    var body = values.slice(1);
    var timestampColumn = headers.indexOf(definition.timestampHeader);
    var ranked = body.map(function (row, index) {
      return { index: index, timestamp: timestampColumn === -1 ? "" : String(row[timestampColumn] || "") };
    }).sort(function (left, right) {
      return left.timestamp === right.timestamp ? left.index - right.index : left.timestamp.localeCompare(right.timestamp);
    });
    if (key !== "review") {
      return { deleteIndexes: ranked.slice(0, body.length - definition.retention).map(function (entry) { return entry.index; }), blocked: false };
    }
    var stateColumn = headers.indexOf("State");
    var open = ranked.filter(function (entry) { return String(body[entry.index][stateColumn] || "OPEN") !== "RESOLVED"; });
    var resolved = ranked.filter(function (entry) { return String(body[entry.index][stateColumn] || "OPEN") === "RESOLVED"; });
    var keepResolved = Math.max(0, definition.retention - open.length);
    return {
      deleteIndexes: resolved.slice(0, Math.max(0, resolved.length - keepResolved)).map(function (entry) { return entry.index; }),
      blocked: open.length > definition.retention
    };
  },

  enforceRetention: function (spreadsheet, key, backup) {
    var plan = BT.Tables.retentionPlan(key, BT.Tables.values(spreadsheet, key));
    if (!plan.deleteIndexes.length) return { deleted: 0, blocked: plan.blocked, deferred: false, backup: backup || null };
    var verified = backup || null;
    if (!verified) {
      try {
        verified = BT.Backup.create(spreadsheet, "History");
      } catch (error) {
        return { deleted: 0, blocked: plan.blocked, deferred: true, backup: null, reason: BT.Util.safeError(error) };
      }
    }
    return { deleted: BT.Tables.deleteBodyRows(spreadsheet, key, plan.deleteIndexes), blocked: plan.blocked, deferred: false, backup: verified };
  }
};
