// Plans and repairs the three Budget Tracker-owned sheets independently of any ledger. Planning is
// read-only: it extracts every recognizable application record, derives the complete desired
// title / spacer / header / body layout, and compares it with the sheet and its native tables.
// Applying rewrites only the owned table region of each sheet in one batch, after the caller has
// made a pre-change backup, then re-plans to prove the result is current.
BT.ProjectSheets = {
  headerIndex: 2,

  cellText: function (value) {
    if (value === null || value === undefined) return "";
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    if (Object.prototype.toString.call(value) === "[object Date]") return BT.Tables.cellValue(value).userEnteredValue.stringValue;
    var text = String(value);
    return /^(true|false)$/i.test(text) ? text.toUpperCase() : text;
  },

  isBlankRow: function (row) {
    return row.every(function (value) { return value === "" || value === null || value === undefined; });
  },

  // Finds a table header within the first ten rows at column and returns every nonblank body row
  // beneath it, so a blank row left by an earlier table append never hides later records.
  readTable: function (sheet, column, headers) {
    if (!sheet || !sheet.getLastRow() || sheet.getMaxColumns() < column + headers.length - 1) return null;
    var top = sheet.getRange(1, column, Math.min(sheet.getLastRow(), 10), headers.length).getValues();
    var expected = headers.join("\u001f");
    var headerOffset = top.findIndex(function (row) {
      return row.map(function (value) { return String(value).trim(); }).join("\u001f") === expected;
    });
    if (headerOffset === -1) return null;
    if (sheet.getLastRow() <= headerOffset + 1) return [];
    return sheet.getRange(headerOffset + 2, column, sheet.getLastRow() - headerOffset - 1, headers.length).getValues()
      .filter(function (row) { return !BT.ProjectSheets.isBlankRow(row); });
  },

  configuration: function (spreadsheet) {
    var sheet = spreadsheet.getSheetByName(BT.Config.configSheet);
    var discovered = null;
    var discover = function () {
      discovered = discovered || BT.ProductionSetup.defaultConfiguration(spreadsheet);
      return discovered;
    };
    var extracted = sheet && sheet.getLastRow() ? BT.Setup.extractConfiguration(sheet.getDataRange().getValues()) : null;
    var source = !sheet || !sheet.getLastRow() ? "DEFAULT" : (extracted ? "EXISTING" : "UNINTERPRETABLE");
    var configuration = extracted || { accounts: {}, sourceFormats: {}, rules: BT.SourceRegistry.defaultDetectionRules() };
    // Existing Config rows are reconciled with the workbook's actual sheet names; accounts missing
    // from Config come from discovery, which already resolves names the same way.
    var reconciled = extracted ? BT.Setup.reconcileLedgerSheets(spreadsheet, configuration) : { issues: [], unresolved: {} };
    BT.SourceRegistry.allAccounts().forEach(function (registered) {
      var account = configuration.accounts[registered.accountId];
      if (!account) configuration.accounts[registered.accountId] = Object.assign({}, discover().accounts[registered.accountId]);
    });
    var validated = BT.Setup.validateConfigValues(BT.Setup.horizontalRows(configuration));
    return { configuration: validated, source: source, issues: reconciled.issues.concat(discovered ? discovered.issues || [] : []),
      unresolvedLedgers: reconciled.unresolved };
  },

  trackerRecords: function (spreadsheet, status) {
    var legacySheets = [];
    var migrations = [];
    var read = BT.ProjectSheets.readTable;
    var fromSheet = function (name, headers) {
      var rows = read(spreadsheet.getSheetByName(name), 1, headers);
      if (rows) {
        legacySheets.push(name);
        migrations.push(name);
      }
      return rows;
    };
    var logFromLegacy = function (rows) {
      return rows && rows.map(function (row) {
        var format = BT.SourceRegistry.bySourceFormatId(String(row[4] || "").trim());
        return [row[0], row[1], row[2], row[3], format ? format.accountId : "", row[4], row[5], row[6], row[7], row[8], row[9], row[10]];
      });
    };
    var columns = BT.Reporting.tableColumns;
    var history = read(status, columns.history, BT.Tables.historyHeaders) ||
      fromSheet(BT.Config.historySheet, BT.Tables.historyHeaders) || [];
    var review = read(status, columns.review, BT.Tables.reviewHeaders) ||
      fromSheet(BT.Config.reviewSheet, BT.Tables.reviewHeaders) || [];
    var log = read(status, columns.log, BT.Setup.logHeaders) ||
      fromSheet(BT.Config.logSheet, BT.Setup.logHeaders) ||
      logFromLegacy(fromSheet(BT.Config.logSheet, BT.Setup.legacyLogHeaders)) || [];
    return { bodies: { history: history, review: review, log: log }, legacySheets: legacySheets, migrations: migrations };
  },

  duplicateRecords: function (sheet) {
    var headers = BT.DuplicateLedger.headers();
    if (!sheet || !sheet.getLastRow()) return { rows: [] };
    var exact = BT.ProjectSheets.readTable(sheet, 1, headers);
    if (exact) return { rows: exact };
    var width = Math.max(1, sheet.getLastColumn());
    var top = sheet.getRange(1, 1, Math.min(sheet.getLastRow(), 20), width).getValues();
    var headerOffset = top.findIndex(function (row) {
      return headers.slice(0, 7).every(function (header, index) { return String(row[index]).trim() === header; });
    });
    if (headerOffset === -1) return { rows: [], uninterpretable: true };
    var found = top[headerOffset].map(function (value) { return String(value).trim(); });
    if (found.some(function (header) { return header && headers.indexOf(header) === -1; })) return { rows: [], uninterpretable: true };
    var body = sheet.getLastRow() > headerOffset + 1 ? sheet.getRange(headerOffset + 2, 1, sheet.getLastRow() - headerOffset - 1, width).getValues() : [];
    return {
      migrated: true,
      rows: body.filter(function (row) { return !BT.ProjectSheets.isBlankRow(row); }).map(function (row) {
        return headers.map(function (header) {
          var index = found.indexOf(header);
          return index === -1 ? "" : row[index];
        });
      })
    };
  },

  sections: function (keys, bodies) {
    return keys.map(function (key) {
      var definition = BT.Tables.definition(key);
      return { key: key, start: definition.startColumn, title: definition.title, headers: Array.from(definition.headers), body: bodies[key] };
    });
  },

  specs: function (spreadsheet, configuration) {
    var tracker = BT.ProjectSheets.trackerRecords(spreadsheet, spreadsheet.getSheetByName(BT.Config.statusSheet));
    var duplicates = BT.ProjectSheets.duplicateRecords(spreadsheet.getSheetByName(BT.Config.duplicateSheet));
    var trackerStart = BT.Reporting.tableColumns.history;
    return [
      { name: BT.Config.configSheet, firstColumn: 1, width: BT.Setup.configWidth, sections: BT.Setup.configTables(configuration.configuration),
        rebuild: configuration.source === "UNINTERPRETABLE", migrations: [], legacySheets: [] },
      { name: BT.Config.statusSheet, firstColumn: trackerStart,
        width: BT.Reporting.tableColumns.log + BT.Setup.logHeaders.length - trackerStart,
        sections: BT.ProjectSheets.sections(["history", "review", "log"], tracker.bodies),
        rebuild: false, migrations: tracker.migrations, legacySheets: tracker.legacySheets },
      { name: BT.Config.duplicateSheet, firstColumn: 1, width: BT.DuplicateLedger.headers().length,
        sections: BT.ProjectSheets.sections(["duplicates"], { duplicates: duplicates.rows }),
        rebuild: Boolean(duplicates.uninterpretable), migrations: duplicates.migrated ? ["earlier duplicate columns"] : [], legacySheets: [] }
    ];
  },

  tablesOnSheet: function (metadata, sheetId) {
    var entry = (metadata.sheets || []).find(function (item) { return item.properties && item.properties.sheetId === sheetId; });
    return entry && entry.tables || [];
  },

  planSheet: function (spreadsheet, metadata, spec) {
    var separator = "\u001f";
    var sheet = spreadsheet.getSheetByName(spec.name);
    var grid = BT.Setup.sectionGrid(spec.sections, spec.firstColumn, spec.width);
    var managed = sheet ? BT.ProjectSheets.tablesOnSheet(metadata, sheet.getSheetId()).filter(function (table) {
      return table.range.endColumnIndex > spec.firstColumn - 1;
    }) : [];
    var claimed = {};
    // Sections that are plain sheet content (the audit log) get no native table; any table left in
    // their region by an earlier layout is unclaimed and removed as stale.
    var tables = spec.sections.filter(function (section) {
      return BT.Tables.definition(section.key).nativeTable !== false;
    }).map(function (section) {
      var definition = BT.Tables.definition(section.key);
      // A table needs at least one body row beyond its header; Sheets itself shows one blank row
      // for an otherwise-empty table, so an empty section still requests that one row explicitly
      // instead of asking for a header-only range.
      var endRowIndex = BT.ProjectSheets.headerIndex + 1 + Math.max(1, section.body.length);
      var atPosition = managed.filter(function (table) {
        return table.range.startRowIndex === BT.ProjectSheets.headerIndex && table.range.startColumnIndex === section.start - 1;
      });
      if (atPosition.length > 1) throw new Error("AMBIGUOUS_PROJECT_TABLE: " + definition.name);
      // Position identifies an owned table: one at the header cell is updated in place, whatever
      // its name or columns, and never deleted and recreated.
      var existing = atPosition[0] || null;
      var op = "CREATE";
      if (existing) {
        claimed[existing.tableId] = true;
        var names = (existing.columnProperties || []).map(function (column) { return column.columnName; }).join(separator);
        var width = existing.range.endColumnIndex - existing.range.startColumnIndex;
        var current = width === section.headers.length && names === section.headers.join(separator);
        // Sheets shows one blank body row in an otherwise empty table; any other length is resized.
        var fits = existing.range.endRowIndex === endRowIndex || (!section.body.length && existing.range.endRowIndex === endRowIndex + 1);
        op = current && fits ? "KEEP" : "UPDATE";
      }
      return { key: section.key, definition: definition, headers: section.headers, existing: existing, op: op,
        startColumnIndex: section.start - 1, endRowIndex: endRowIndex };
    });
    var stale = managed.filter(function (table) { return !claimed[table.tableId]; });
    var taken = {};
    (metadata.sheets || []).forEach(function (entry) {
      (entry.tables || []).forEach(function (table) {
        if (stale.indexOf(table) === -1) taken[table.name] = true;
      });
    });
    tables.forEach(function (table) {
      if (table.op === "KEEP") return;
      var desired = table.definition.name;
      if (table.existing && table.existing.name === desired) {
        table.name = desired;
        return;
      }
      if (!taken[desired]) table.name = desired;
      else table.name = table.existing ? table.existing.name : desired + " (Budget Tracker)";
      taken[table.name] = true;
    });
    var contentMatches = false;
    if (sheet) {
      var lastColumn = spec.firstColumn + spec.width - 1;
      if (sheet.getMaxColumns() >= lastColumn) {
        var rows = Math.max(grid.length, sheet.getLastRow());
        var columns = Math.max(spec.width, Math.min(sheet.getMaxColumns(), sheet.getLastColumn()) - spec.firstColumn + 1);
        var range = sheet.getRange(1, spec.firstColumn, rows, columns);
        var values = range.getValues();
        var formulas = range.getFormulas();
        contentMatches = values.every(function (row, rowIndex) {
          return row.every(function (value, columnIndex) {
            var desired = grid[rowIndex] && columnIndex < spec.width ? grid[rowIndex][columnIndex] : "";
            return !formulas[rowIndex][columnIndex] && BT.ProjectSheets.cellText(value) === BT.ProjectSheets.cellText(desired);
          });
        });
      }
    }
    // "changed" is cell or structure repair; a missing or misfit native table alone is a
    // non-destructive enhancement that is retried on every Setup until Google accepts it.
    var changed = !sheet || !contentMatches || stale.length > 0 || spec.legacySheets.length > 0;
    var nativePending = tables.some(function (table) { return table.op !== "KEEP"; });
    var actions = [];
    var label = function (name) { return spec.name + " / " + name; };
    if (!sheet) actions.push({ code: "CREATE_PROJECT_SHEET", target: spec.name });
    else if (changed) actions.push({ code: spec.rebuild ? "REBUILD_PROJECT_SHEET" : "REPAIR_PROJECT_SHEET", target: spec.name });
    if (changed) {
      spec.migrations.forEach(function (source) { actions.push({ code: "MIGRATE_PROJECT_TABLE", target: label(source) }); });
      stale.forEach(function (table) { actions.push({ code: "REMOVE_STALE_NATIVE_TABLE", target: label(table.name) }); });
    }
    tables.forEach(function (table) {
      if (table.op === "CREATE") actions.push({ code: "CREATE_NATIVE_TABLE", target: label(table.name) });
      if (table.op === "UPDATE") actions.push({ code: "UPDATE_NATIVE_TABLE", target: label(table.name) });
    });
    return { name: spec.name, sheet: sheet, spec: spec, grid: grid, tables: tables, stale: stale, changed: changed,
      nativePending: nativePending, actions: actions };
  },

  plan: function (spreadsheet, options) {
    var settings = options || {};
    var metadata = settings.metadata || BT.Tables.metadata(spreadsheet);
    if (!metadata) throw new Error("ADVANCED_SHEETS_REQUIRED");
    var configuration = settings.configuration ? { configuration: settings.configuration, source: "PROVIDED", issues: [] } :
      BT.ProjectSheets.configuration(spreadsheet);
    var sheets = BT.ProjectSheets.specs(spreadsheet, configuration).map(function (spec) {
      return BT.ProjectSheets.planSheet(spreadsheet, metadata, spec);
    });
    return {
      configuration: configuration.configuration, issues: configuration.issues, unresolvedLedgers: configuration.unresolvedLedgers || {}, sheets: sheets,
      actions: [].concat.apply([], sheets.map(function (sheet) { return sheet.actions; })),
      legacySheets: [].concat.apply([], sheets.map(function (sheet) { return sheet.spec.legacySheets; }))
    };
  },

  // Confirms one native table after its own API call: the table sits at its planned position with
  // its planned column names, and the header cells hold the same text. A mismatch gets one header
  // rewrite and recheck; anything still wrong fails instead of being assumed to have worked.
  verifyTable: function (spreadsheet, sheet, table, tableId) {
    var expected = Array.from(table.headers).join("\u001f");
    var check = function () {
      var found = BT.ProjectSheets.tablesOnSheet(BT.Tables.metadata(spreadsheet), sheet.getSheetId()).find(function (candidate) {
        return tableId ? candidate.tableId === tableId :
          candidate.range.startRowIndex === BT.ProjectSheets.headerIndex && candidate.range.startColumnIndex === table.startColumnIndex;
      });
      if (!found) return "table not found after the API call";
      var range = found.range;
      if (range.startRowIndex !== BT.ProjectSheets.headerIndex || range.startColumnIndex !== table.startColumnIndex ||
        range.endColumnIndex !== table.startColumnIndex + table.headers.length || range.endRowIndex < table.endRowIndex) {
        return "table range is not the planned range";
      }
      var names = (found.columnProperties || []).map(function (column) { return column.columnName; }).join("\u001f");
      if (names !== expected) return "table column names differ from the planned headers";
      var cells = sheet.getRange(BT.ProjectSheets.headerIndex + 1, table.startColumnIndex + 1, 1, table.headers.length).getValues()[0];
      if (cells.map(function (value) { return String(value).trim(); }).join("\u001f") !== expected) return "header cells differ from the planned headers";
      return null;
    };
    var problem = check();
    if (problem) {
      sheet.getRange(BT.ProjectSheets.headerIndex + 1, table.startColumnIndex + 1, 1, table.headers.length).setValues([Array.from(table.headers)]);
      SpreadsheetApp.flush();
      problem = check();
    }
    if (problem) throw new Error("PROJECT_TABLE_VERIFY_FAILED: " + problem);
  },

  // Rebuilds one owned sheet. The cells come first and are mandatory: grow the grid and flush,
  // write the planned cells, and give a blank tracker report area a Setup-in-progress skeleton.
  // Native tables are an enhancement over those cells: each is created or updated in its own call
  // and verified, and a failed call or verification is skipped (the plain range stays in use)
  // instead of failing Setup. Every step is labeled so a failure names the sheet and operation.
  applySheet: function (spreadsheet, plan) {
    var skipped = [];
    if (!plan.changed && !plan.nativePending) return skipped;
    if (typeof Sheets === "undefined") throw new Error("ADVANCED_SHEETS_REQUIRED");
    var spec = plan.spec;
    var step = function (operation, callback) { return BT.Setup.step(spec.name, operation, callback); };
    var sheet = plan.sheet || step("create sheet", function () { return spreadsheet.insertSheet(spec.name); });
    var lastColumn = spec.firstColumn + spec.width - 1;
    var rowsNeeded = Math.max.apply(null, [plan.grid.length].concat(plan.tables.map(function (table) { return table.endRowIndex; })));
    step("expand grid", function () {
      if (sheet.getMaxColumns() < lastColumn) sheet.insertColumnsAfter(sheet.getMaxColumns(), lastColumn - sheet.getMaxColumns());
      if (sheet.getMaxRows && sheet.getMaxRows() < rowsNeeded) sheet.insertRowsAfter(sheet.getMaxRows(), rowsNeeded - sheet.getMaxRows());
      // The Advanced Sheets API reads the document independently of SpreadsheetApp; it must see the
      // expanded grid before any request references it.
      SpreadsheetApp.flush();
    });
    var sheetId = sheet.getSheetId();
    var clearColumns = Math.max(spec.width, Math.min(sheet.getMaxColumns(), sheet.getLastColumn()) - spec.firstColumn + 1);
    var send = function (operation, requests) {
      return step(operation, function () { return Sheets.Spreadsheets.batchUpdate({ requests: requests }, spreadsheet.getId()); });
    };
    var writeGrid = function (operation) {
      send(operation, [{ updateCells: { fields: "userEnteredValue",
        range: { sheetId: sheetId, startRowIndex: 0, endRowIndex: plan.grid.length, startColumnIndex: spec.firstColumn - 1, endColumnIndex: lastColumn },
        rows: plan.grid.map(function (row) { return { values: row.map(BT.Tables.cellValue) }; }) } }]);
    };
    if (plan.changed) {
      plan.stale.forEach(function (table) { send("delete stale table " + table.name, [{ deleteTable: { tableId: table.tableId } }]); });
      send("clear", [{ updateCells: { fields: "userEnteredValue", range: { sheetId: sheetId, startRowIndex: 0,
        endRowIndex: Math.max(plan.grid.length, sheet.getLastRow()), startColumnIndex: spec.firstColumn - 1, endColumnIndex: spec.firstColumn - 1 + clearColumns } } }]);
      writeGrid("write grid");
      if (spec.name === BT.Config.statusSheet) step("write report skeleton", function () { BT.ProjectSheets.writeReportSkeleton(sheet); });
    }
    // One table request per call: live exports showed that several addTable/updateTable requests in
    // one batch wrote later tables' column names over row 3 from column C.
    var attempted = false;
    plan.tables.forEach(function (table) {
      if (table.op === "KEEP") return;
      attempted = true;
      var range = { sheetId: sheetId, startRowIndex: BT.ProjectSheets.headerIndex, endRowIndex: table.endRowIndex,
        startColumnIndex: table.startColumnIndex, endColumnIndex: table.startColumnIndex + table.headers.length };
      var operation = (table.op === "CREATE" ? "create " : "update ") + table.name + " table";
      try {
        var tableId = null;
        if (table.op === "CREATE") {
          // A create sends only the name and range: the header cells are already written, and Sheets
          // names each column from them. Live, a create that also sent 43 typed column properties
          // for the duplicates table failed with Google's opaque "Internal error encountered".
          var response = send(operation, [{ addTable: { table: { name: table.name, range: range } } }]);
          var reply = response && response.replies && response.replies[0] && response.replies[0].addTable;
          tableId = reply && reply.table ? reply.table.tableId : null;
          var created = reply && reply.table ? reply.table : null;
          var names = (created && created.columnProperties || []).map(function (column) { return column.columnName; });
          if (created && names.join("\u001f") !== Array.from(table.headers).join("\u001f")) {
            operation = "name " + table.name + " table columns";
            send(operation, [{ updateTable: { fields: "columnProperties", table: { tableId: tableId,
              columnProperties: table.headers.map(function (header, index) { return { columnIndex: index, columnName: header }; }) } } }]);
          }
        } else {
          tableId = table.existing.tableId;
          send(operation, [{ updateTable: { fields: "name,range,columnProperties", table: { tableId: tableId, name: table.name, range: range,
            columnProperties: table.headers.map(function (header, index) { return { columnIndex: index, columnName: header, columnType: "TEXT" }; }) } } }]);
        }
        operation = "verify " + table.name + " table";
        step(operation, function () { BT.ProjectSheets.verifyTable(spreadsheet, sheet, table, tableId); });
      } catch (error) {
        var reason = error && error.message ? String(error.message).replace(/^SETUP_FAILED: .*\| Reason: /, "") : "";
        // The code alone collapses a Google API failure to UNEXPECTED_ERROR; the redacted, bounded
        // reason keeps the operation that actually failed diagnosable from the report.
        skipped.push({ sheet: spec.name, table: table.name, operation: operation, code: BT.Util.safeError({ message: reason }),
          reason: BT.Sanitizer.redact(reason).slice(0, 300) });
      }
    });
    // Rewriting the planned cells after any table call also undoes header text a failed or
    // partially applied table request may have left behind.
    if (attempted) writeGrid("rewrite grid after tables");
    step("format", function () {
      spec.sections.forEach(function (section) {
        sheet.getRange(1, section.start, 1, 1).setFontWeight("bold");
        sheet.getRange(BT.ProjectSheets.headerIndex + 1, section.start, 1, section.headers.length).setFontWeight("bold");
      });
      if (spec.name === BT.Config.configSheet) BT.Setup.formatConfig(sheet);
      if (spec.name === BT.Config.duplicateSheet) sheet.setFrozenRows(BT.ProjectSheets.headerIndex + 1);
      if (spec.name === BT.Config.statusSheet) sheet.hideColumns(BT.Reporting.tableColumns.log, BT.Setup.logHeaders.length);
    });
    return skipped;
  },

  // A blank tracker report area gets a minimal status before any native-table call, so a later
  // failure never leaves the application's primary sheet looking empty. The final report replaces it.
  writeReportSkeleton: function (sheet) {
    var area = sheet.getRange(1, 1, 3, 6);
    if (!area.getValues().every(BT.ProjectSheets.isBlankRow)) return;
    area.setValues([
      ["Budget Tracker", "", "", "", "", ""],
      ["Latest action", "Setup", "SETUP IN PROGRESS", "", "", ""],
      ["Next action", "Run Setup again if this status remains.", "", "", "", ""]
    ]);
  },

  // Applies a plan made under the same document lock (after a pre-change backup whenever cells or
  // structure change), re-plans to prove every owned sheet's cells are now current, and only then
  // removes legacy sheets whose rows it migrated. Skipped native tables are returned, not failed:
  // the plain range serves until a later Setup creates the table.
  apply: function (spreadsheet, plan) {
    var skippedTables = [];
    plan.sheets.forEach(function (sheetPlan) {
      skippedTables = skippedTables.concat(BT.ProjectSheets.applySheet(spreadsheet, sheetPlan));
    });
    var verification = BT.ProjectSheets.plan(spreadsheet, { configuration: plan.configuration });
    var unfinished = verification.sheets.filter(function (sheetPlan) { return sheetPlan.changed; });
    if (unfinished.length) {
      throw new Error("PROJECT_SHEET_VERIFY_FAILED: " + unfinished.map(function (sheetPlan) { return sheetPlan.name; }).join(", "));
    }
    plan.legacySheets.forEach(function (name) {
      var legacy = spreadsheet.getSheetByName(name);
      if (legacy) spreadsheet.deleteSheet(legacy);
    });
    return { changedSheets: plan.sheets.filter(function (sheetPlan) { return sheetPlan.changed; }).map(function (sheetPlan) { return sheetPlan.name; }),
      skippedTables: skippedTables };
  }
};
