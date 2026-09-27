import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { makeContext } from "./sheet-mocks.mjs";
import { buildDevWorkbook, buildProductionWorkbook, columnNumber, fakeSheets, loadProductionShape, loadWorkbookShape } from "./workbook-shape.mjs";

test("DEV workbook shape fixture holds structure only", () => {
  const shape = loadWorkbookShape();
  const text = JSON.stringify(shape);
  assert.ok(!/https?:\/\//.test(text), "fixture must not contain links");
  assert.ok(!/\d{5,}/.test(text), "fixture must not contain identifiers or account numbers");
  assert.deepEqual(shape.projectSheets.map((entry) => entry.name), ["_Budget Tracker Config", "_Budget Tracker", "_Budget Tracker Duplicates"]);
  shape.projectSheets.forEach((entry) => entry.tables.forEach((table) => {
    assert.equal(table.titleRow, 1);
    assert.equal(table.headerRow, 3);
    assert.ok(Object.keys(table).every((key) => ["title", "startColumn", "titleRow", "headerRow", "bodyRows", "blankBody", "nativeName", "headers"].includes(key)));
  }));
});

test("production workbook shape fixture holds structure only and matches supported ledgers", () => {
  const { BT } = makeContext();
  const shape = loadProductionShape();
  const text = JSON.stringify(shape);
  assert.ok(!/https?:\/\//.test(text), "fixture must not contain links");
  assert.ok(!/\d{5,}/.test(text), "fixture must not contain identifiers, dates, or account numbers");
  assert.deepEqual(shape.ledgers.map((entry) => entry.name), Array.from(BT.SourceRegistry.ledgerSheetNames()));
  shape.ledgers.forEach((entry) => {
    assert.ok(Object.keys(entry).every((key) => ["name", "headerRow", "table", "headers"].includes(key)));
    const account = BT.SourceRegistry.allAccounts().find((item) => item.destinationTab === entry.name);
    const known = BT.Schema.recognizedHeadersForAccount(account.accountId);
    assert.ok(entry.headers.every((header) => known.includes(header)), `${entry.name} headers are recognized source headers`);
  });
});

test("DEV workbook shape headers are schemas the code knows", () => {
  const { BT } = makeContext();
  const shape = loadWorkbookShape();
  const known = [BT.Setup.accountHeaders, BT.Setup.sourceFormatHeaders, BT.Setup.ruleHeaders, ["Column", "Purpose"],
    BT.Tables.historyHeaders, BT.Tables.reviewHeaders, BT.Setup.logHeaders, BT.DuplicateLedger.headers()].map((headers) => Array.from(headers).join("|"));
  shape.projectSheets.forEach((entry) => entry.tables.forEach((table) => {
    assert.ok(known.includes(table.headers.join("|")), `${entry.name} ${table.title} headers are recognized`);
  }));
});

test("DEV workbook shape canonical target matches code table definitions", () => {
  const { BT } = makeContext();
  const shape = loadWorkbookShape();
  Object.entries(shape.canonicalTarget).filter(([name]) => name !== "layout").forEach(([sheetName, tables]) => {
    Object.entries(tables).forEach(([key, column]) => {
      const definition = BT.Tables.definition(key);
      assert.equal(definition.sheetName, sheetName);
      assert.equal(definition.startColumn, columnNumber(column), `${key} starts at ${column}`);
    });
  });
});

test("DEV workbook shape builds mocks with arbitrary native-table names", () => {
  const context = makeContext();
  const { spreadsheet, ledgers, unrelated } = buildDevWorkbook(context);
  context.Sheets = fakeSheets(spreadsheet);
  const BT = context.BT;
  assert.equal(spreadsheet.getSheets().length, 3 + 10 + 2);
  assert.equal(BT.Tables.native(spreadsheet, "history").name, "Action_history");
  assert.equal(BT.Tables.native(spreadsheet, "review").name, "Import_review_cases");
  assert.equal(BT.Tables.native(spreadsheet, "log", true), null, "the audit log is not a native table");
  assert.equal(BT.Tables.native(spreadsheet, "duplicates").name, "Kept_duplicate_candidates");
  assert.doesNotThrow(() => BT.Setup.validateConfig(spreadsheet.getSheetByName(BT.Config.configSheet)));
  assert.equal(BT.Setup.rowsAt(spreadsheet.getSheetByName(BT.Config.statusSheet), 28, BT.Setup.logHeaders).length, 20);
  ledgers.forEach((ledger) => {
    const region = BT.Tables.ledgerRegion(spreadsheet, ledger.sheet, 2, ledger.account.accountId);
    assert.ok(region.table && !region.issue, `${ledger.sheet.getName()} table adopts by position`);
  });
  assert.ok(unrelated.every((sheet) => sheet.formulas[0][1].startsWith("=")));
});

test("fake Sheets service rejects overlapping and duplicate-named tables", () => {
  const context = makeContext();
  const { spreadsheet, projects } = buildDevWorkbook(context, { ledgers: false });
  const service = fakeSheets(spreadsheet);
  const config = projects[0].sheet;
  const add = (name, startColumnIndex) => service.Spreadsheets.batchUpdate({ requests: [{ addTable: { table: {
    name, range: { sheetId: config.getSheetId(), startRowIndex: 2, endRowIndex: 5, startColumnIndex, endColumnIndex: startColumnIndex + 4 },
    columnProperties: [] } } }] });
  assert.throws(() => add("Overlapping", 20), /overlaps/);
  assert.throws(() => add("Accounts", 30), /duplicate table name/);
  assert.doesNotThrow(() => add("Unused", 30));
});

function snapshot(spreadsheet) {
  return JSON.stringify({
    sheets: spreadsheet.getSheets().map((sheet) => [sheet.getName(), sheet.values, sheet.formulas]),
    tables: spreadsheet.nativeTables || []
  });
}

function installation(options = {}) {
  const context = makeContext({ BT_BUILD_ENVIRONMENT: "PRODUCTION" });
  const workbook = options.production ? buildProductionWorkbook(context, options) : buildDevWorkbook(context, options);
  const folders = new Map();
  const parent = {
    getFoldersByName: (name) => {
      const matches = [...folders.values()].filter((folder) => folder.name === name);
      let index = 0;
      return { hasNext: () => index < matches.length, next: () => matches[index++] };
    },
    createFolder: (name) => {
      const id = `folder-${folders.size + 1}`;
      const folder = { getId: () => id, name };
      folders.set(id, folder);
      return folder;
    }
  };
  Object.assign(context, {
    SpreadsheetApp: { getActiveSpreadsheet: () => workbook.spreadsheet, flush: () => {} },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    DriveApp: {
      getFileById: () => ({ getParents: () => ({ hasNext: () => true, next: () => parent }) }),
      getFolderById: (id) => {
        if (!folders.has(id)) throw new Error("missing folder");
        return folders.get(id);
      }
    },
    Sheets: fakeSheets(workbook.spreadsheet)
  });
  // Import re-reads approved files by Drive ID; the mock Inbox answers from whatever list() returns now.
  context.BT.DriveInbox.read = (id) => {
    const found = context.BT.DriveInbox.list().find((file) => file.id === id);
    if (!found) throw new Error("FILE_NOT_FOUND");
    return found;
  };
  context.backups = 0;
  context.BT.Backup.create = () => {
    context.backups += 1;
    return { id: `backup-${context.backups}`, name: "pre-change backup" };
  };
  return { context, BT: context.BT, folders, ...workbook };
}

function tableAt(spreadsheet, sheetName, column) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  const matches = spreadsheet.nativeTables.filter((table) => table.range.sheetId === sheet.getSheetId() &&
    table.range.startRowIndex === 2 && table.range.startColumnIndex === column - 1);
  assert.equal(matches.length, 1, `${sheetName} has one table at column ${column}`);
  return matches[0];
}

const nativeKeys = ["accounts", "sourceFormats", "rules", "guide", "headerAliases", "history", "review", "duplicates"];

function assertProjectSheetsComplete(BT, spreadsheet) {
  for (const key of nativeKeys.concat("log")) {
    const definition = BT.Tables.definition(key);
    const sheet = spreadsheet.getSheetByName(definition.sheetName);
    assert.equal(sheet.getRange(1, definition.startColumn, 1, 1).getValues()[0][0], definition.title, `${key} title`);
    assert.ok(sheet.getRange(2, definition.startColumn, 1, definition.headers.length).getValues()[0].every((value) => value === ""), `${key} spacer`);
    assert.deepEqual(sheet.getRange(3, definition.startColumn, 1, definition.headers.length).getValues()[0], Array.from(definition.headers), `${key} header cells`);
    const enabledIndex = Array.from(definition.headers).indexOf("Enabled");
    if (enabledIndex !== -1) {
      BT.Tables.values(spreadsheet, key).slice(1).forEach((row, rowIndex) => {
        if (row[enabledIndex] !== "") assert.equal(typeof row[enabledIndex], "boolean", `${key} row ${rowIndex} Enabled is a real boolean, not text`);
      });
    }
    if (key === "log") {
      assert.equal(BT.Tables.native(spreadsheet, key, true), null, "the audit log is not a native table");
      continue;
    }
    const table = tableAt(spreadsheet, definition.sheetName, definition.startColumn);
    assert.deepEqual(table.columnProperties.map((column) => column.columnName), Array.from(definition.headers), `${key} table columns`);
    assert.ok(table.range.endRowIndex >= 4, `${key} table has at least one body row`);
    assert.ok(BT.Tables.native(spreadsheet, key), `${key} resolves by position and headers`);
  }
  assert.doesNotThrow(() => BT.Setup.validateConfig(spreadsheet.getSheetByName(BT.Config.configSheet)));
}

const plain = (value) => JSON.parse(JSON.stringify(value));
const actionLines = (plan) => Array.from(plan.actions, (action) => `${action.code}: ${action.target}`);
const letters = (column) => column <= 26 ? String.fromCharCode(64 + column) : letters(Math.floor((column - 1) / 26)) + String.fromCharCode(65 + ((column - 1) % 26));

test("project sheets are created from nothing at the contract cells and a second plan has zero actions", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.deepEqual(plain(plan.actions.filter((action) => action.code === "CREATE_PROJECT_SHEET").map((action) => action.target)),
    [BT.Config.configSheet, BT.Config.statusSheet, BT.Config.duplicateSheet]);
  BT.ProjectSheets.apply(spreadsheet, plan);
  assertProjectSheetsComplete(BT, spreadsheet);
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  assert.deepEqual(["A", "G", "O", "U", "Y"].map((column) => config.getRange(1, columnNumber(column), 1, 1).getValues()[0][0]),
    ["[Accounts]", "[Source Formats]", "[Detection Rules]", "Column Guide", "[Header Aliases]"]);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.deepEqual(["G", "N", "AB"].map((column) => status.getRange(1, columnNumber(column), 1, 1).getValues()[0][0]),
    ["Action history", "Import review cases", "Audit log"]);
  assert.equal(letters(BT.Tables.definition("review").startColumn + BT.Tables.reviewHeaders.length - 1), "Z");
  for (let column = columnNumber("AB"); column <= columnNumber("AM"); column += 1) assert.ok(status.isColumnHiddenByUser(column), `audit log column ${letters(column)} hidden`);
  assert.equal(spreadsheet.getSheetByName(BT.Config.duplicateSheet).getFrozenRows(), 3);
  ["headerAliases", "history", "review", "duplicates"].forEach((key) => {
    const definition = BT.Tables.definition(key);
    assert.equal(tableAt(spreadsheet, definition.sheetName, definition.startColumn).range.endRowIndex, 4, `${key} empty table has one blank body row`);
  });
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("project tables are sent one per call and survive the live multi-table header misplacement", () => {
  const { BT, context, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  // Observed in live production exports: in a batch with several table requests, every table
  // after the first also had its column names written into row 3 starting at column C.
  const batchUpdate = context.Sheets.Spreadsheets.batchUpdate;
  let tableBatches = 0;
  context.Sheets.Spreadsheets.batchUpdate = (body, id) => {
    const tables = body.requests.map((request) => request.addTable || request.updateTable).filter(Boolean).map((entry) => entry.table);
    if (tables.length) tableBatches += 1;
    const result = batchUpdate(body, id);
    tables.slice(1).forEach((table) => {
      const sheet = spreadsheet.getSheets().find((entry) => entry.getSheetId() === table.range.sheetId);
      const names = (table.columnProperties || spreadsheet.nativeTables.find((entry) => entry.name === table.name).columnProperties).map((column) => column.columnName);
      sheet.getRange(3, 3, 1, names.length).setValues([names]);
    });
    return result;
  };
  BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet));
  assert.equal(tableBatches, nativeKeys.length, "each project table is its own call");
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("a native-table call that leaks into the tracker's A:F area is corrected by the final Setup report", () => {
  const { context, BT, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  // A:F on _Budget Tracker is owned only by BT.Reporting.show(), never by ProjectSheets (whose own
  // spec for this sheet starts at column G). Simulate a Sheets API side effect that nonetheless
  // lands garbage in that region during the Action history table's own create call.
  const batchUpdate = context.Sheets.Spreadsheets.batchUpdate;
  context.Sheets.Spreadsheets.batchUpdate = (body, id) => {
    const result = batchUpdate(body, id);
    const touchesTracker = body.requests.some((request) =>
      (request.addTable && request.addTable.table.name === "Action history") ||
      (request.updateTable && request.updateTable.table.name === "Action history"));
    if (touchesTracker) spreadsheet.getSheetByName(BT.Config.statusSheet).getRange(3, 3, 1, 4).setValues([["Corrupt", "Header", "Values", "Here"]]);
    return result;
  };
  const result = BT.ProductionSetup.apply();
  assert.equal(result.status, "READY");
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.ok(!status.values.some((row) => row.includes("Corrupt")), "the final report overwrites any A:F corruption left by a table call");
  assert.match(String(status.values[0][0]), /^Budget Tracker/);
  assert.equal(status.values[1][1], "Setup");
  assertProjectSheetsComplete(BT, spreadsheet);
});

const internalError = "API call to sheets.spreadsheets.batchUpdate failed with error: Internal error encountered.";

// Makes the fake Sheets service reject addTable for the named tables the way the live service did.
function failAddTable(context, names) {
  const batchUpdate = context.Sheets.Spreadsheets.batchUpdate;
  const failing = new Set(names);
  context.Sheets.Spreadsheets.batchUpdate = (body, id) => {
    if (body.requests.some((request) => request.addTable && failing.has(request.addTable.table.name))) throw new Error(internalError);
    return batchUpdate(body, id);
  };
  return () => { context.Sheets.Spreadsheets.batchUpdate = batchUpdate; };
}

test("a failing native-table API call is skipped with its sheet, operation, and code; the cells stay usable", () => {
  const { BT, context, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  failAddTable(context, ["Source Formats"]);
  const result = BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet));
  assert.deepEqual(plain(result.skippedTables), [{ sheet: BT.Config.configSheet, table: "Source Formats", operation: "create Source Formats table", code: "UNEXPECTED_ERROR", reason: internalError }]);
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  assert.deepEqual(config.getRange(3, 7, 1, BT.Setup.sourceFormatHeaders.length).getValues()[0], Array.from(BT.Setup.sourceFormatHeaders));
  assert.doesNotThrow(() => BT.Setup.validateConfig(config));
  assert.equal(BT.Tables.native(spreadsheet, "sourceFormats", true), null);
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), ["CREATE_NATIVE_TABLE: _Budget Tracker Config / Source Formats"]);
});

test("a table whose header cells come back wrong is repaired once or skipped, and retried as an update", () => {
  const { BT, context, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  const batchUpdate = context.Sheets.Spreadsheets.batchUpdate;
  context.Sheets.Spreadsheets.batchUpdate = (body, id) => {
    const result = batchUpdate(body, id);
    const added = body.requests.find((request) => request.addTable && request.addTable.table.name === "Action history");
    if (added) spreadsheet.nativeTables.find((table) => table.name === "Action history").columnProperties[0].columnName = "Account ID";
    return result;
  };
  const result = BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet));
  assert.deepEqual(plain(result.skippedTables), [{ sheet: BT.Config.statusSheet, table: "Action history", operation: "verify Action history table", code: "PROJECT_TABLE_VERIFY_FAILED",
    reason: "PROJECT_TABLE_VERIFY_FAILED: table column names differ from the planned headers" }]);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.deepEqual(status.getRange(3, 7, 1, BT.Tables.historyHeaders.length).getValues()[0], Array.from(BT.Tables.historyHeaders));
  context.Sheets.Spreadsheets.batchUpdate = batchUpdate;
  const retry = BT.ProjectSheets.plan(spreadsheet);
  assert.deepEqual(actionLines(retry), ["UPDATE_NATIVE_TABLE: _Budget Tracker / Action history"]);
  BT.ProjectSheets.apply(spreadsheet, retry);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("a table at a project position with other columns is updated in place, not deleted and recreated", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  const review = spreadsheet.nativeTables.find((table) => table.name === "Import_review_cases");
  review.range.endColumnIndex = 13 + 15;
  review.columnProperties = Array.from({ length: 15 }, (_, index) => ({ columnIndex: index, columnName: index < 13 ? BT.Tables.reviewHeaders[index] : `Old ${index}` }));
  const reviewBefore = plain(BT.Tables.rangeValues(spreadsheet, { range: { ...review.range, endColumnIndex: 13 + 13 }, sheetName: status.getName() }));
  const lines = actionLines(BT.ProjectSheets.plan(spreadsheet));
  assert.ok(lines.includes("UPDATE_NATIVE_TABLE: _Budget Tracker / Import review cases"), lines.join("\n"));
  assert.ok(!lines.some((line) => line.startsWith("REMOVE_STALE_NATIVE_TABLE")), lines.join("\n"));
  BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet));
  const updated = tableAt(spreadsheet, BT.Config.statusSheet, 14);
  assert.equal(updated.tableId, review.tableId);
  assert.equal(updated.range.endColumnIndex - updated.range.startColumnIndex, 13);
  assert.deepEqual(plain(BT.Tables.values(spreadsheet, "review")), reviewBefore);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("a blank tracker report area shows Setup in progress before any later step can fail", () => {
  const { BT, context, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  const batchUpdate = context.Sheets.Spreadsheets.batchUpdate;
  let duplicatesId = null;
  context.Sheets.Spreadsheets.batchUpdate = (body, id) => {
    const duplicates = spreadsheet.getSheetByName(BT.Config.duplicateSheet);
    duplicatesId = duplicates ? duplicates.getSheetId() : duplicatesId;
    if (body.requests.some((request) => request.updateCells && request.updateCells.range.sheetId === duplicatesId)) throw new Error(internalError);
    return batchUpdate(body, id);
  };
  assert.throws(() => BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet)),
    /SETUP_FAILED: Sheet: _Budget Tracker Duplicates \| Operation: clear \|/);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.deepEqual(plain(status.getRange(1, 1, 2, 3).getValues()), [["Budget Tracker", "", ""], ["Latest action", "Setup", "SETUP IN PROGRESS"]]);
});

test("Setup finishes when Google rejects the duplicates table, a rerun retries it without harm, and a later success completes it", () => {
  const { context, BT, spreadsheet, ledgers, unrelated } = installation({ production: true });
  const restore = failAddTable(context, ["Kept duplicate candidates"]);
  const result = BT.ProductionSetup.apply();
  assert.equal(result.status, "READY_WITH_ISSUES");
  assert.equal(result.blocked, 1, "Alpha has no pre-existing native table in this fixture");
  assert.equal(result.skippedTables, 1);
  assert.equal(context.backups, 1);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.match(String(status.values[0][0]), /^Budget Tracker/);
  assert.equal(status.values[1][1], "Setup");
  assert.ok(status.values.some((row) => row[0] === "_Budget Tracker Duplicates / Kept duplicate candidates" && row[1] === "WARNING" &&
    String(row[2]).startsWith("NATIVE_TABLE_SKIPPED: create Kept duplicate candidates table") &&
    String(row[2]).includes("UNEXPECTED_ERROR: " + internalError)), "skip is reported with the underlying reason");
  assert.equal(BT.Tables.values(spreadsheet, "history").length, 2, "Setup is recorded in history");
  const duplicates = spreadsheet.getSheetByName(BT.Config.duplicateSheet);
  const headers = Array.from(BT.DuplicateLedger.headers());
  assert.equal(headers.length, 43);
  assert.equal(duplicates.getRange(1, 1, 1, 1).getValues()[0][0], "Kept duplicate candidates");
  assert.deepEqual(duplicates.getRange(3, 1, 1, headers.length).getValues()[0], headers);
  assert.equal(spreadsheet.nativeTables.filter((table) => table.range.sheetId === duplicates.getSheetId()).length, 0);
  assert.equal(BT.Tables.get(spreadsheet, "duplicates").fallback, true);
  nativeKeys.filter((key) => key !== "duplicates").forEach((key) => {
    const definition = BT.Tables.definition(key);
    assert.ok(tableAt(spreadsheet, definition.sheetName, definition.startColumn), `${key} table exists`);
  });
  ledgers.filter(({ entry }) => entry.name !== "Alpha").forEach(({ sheet, entry }) => assert.equal(sheet.values[0][0], entry.headers[0], `${sheet.getName()} adopted untouched, no title row`));

  // Everything except the tracker's per-run report (A:F) and its growing Action history (G:L).
  const state = () => JSON.stringify({ sheets: spreadsheet.getSheets().filter((sheet) => sheet.getName() !== BT.Config.statusSheet).map((sheet) => [sheet.getName(), sheet.values, sheet.formulas]),
    tracker: status.values.map((row) => row.slice(13)), tables: spreadsheet.nativeTables.filter((table) => table.range.sheetId !== status.getSheetId()) });
  const unrelatedBefore = JSON.stringify(unrelated.map((sheet) => [sheet.values, sheet.formulas]));
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [
    "CREATE_NATIVE_TABLE: _Budget Tracker Duplicates / Kept duplicate candidates", "LEDGER_BLOCKED: Alpha (NATIVE_TABLE_REQUIRED)"
  ]);
  const before = state();
  const second = BT.ProductionSetup.apply();
  assert.equal(second.status, "READY_WITH_ISSUES");
  assert.equal(second.blocked, 1);
  assert.equal(second.skippedTables, 1);
  assert.equal(context.backups, 1, "a native-table retry makes no backup");
  const history = BT.Tables.values(spreadsheet, "history").length;
  assert.equal(state(), before, "second run changes nothing but its own report and history");
  assert.equal(JSON.stringify(unrelated.map((sheet) => [sheet.values, sheet.formulas])), unrelatedBefore);

  const row = headers.map((header) => `SAMPLE ${header}`);
  assert.equal(BT.Tables.append(spreadsheet, "duplicates", [row]), 1, "the plain range accepts rows");
  restore();
  const third = BT.ProductionSetup.apply();
  assert.equal(third.status, "READY_WITH_ISSUES", "Alpha remains blocked; only the duplicates table healed");
  assert.equal(third.blocked, 1);
  assert.equal(context.backups, 1);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.deepEqual(plain(BT.Tables.values(spreadsheet, "duplicates").slice(1)), [row]);
  assert.ok(BT.Tables.values(spreadsheet, "history").length > history);
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), ["LEDGER_BLOCKED: Alpha (NATIVE_TABLE_REQUIRED)"]);
});

test("the empty duplicates table is created at A3:AQ4 by name and range only, then kept and filled from row 4", () => {
  const { context, BT, spreadsheet } = installation({ production: true });
  BT.ProductionSetup.apply();
  const duplicates = spreadsheet.getSheetByName(BT.Config.duplicateSheet);
  const creates = context.Sheets.requests.filter((request) => request.addTable && request.addTable.table.range.sheetId === duplicates.getSheetId());
  assert.equal(creates.length, 1);
  assert.deepEqual(plain(creates[0].addTable.table), { name: "Kept duplicate candidates",
    range: { sheetId: duplicates.getSheetId(), startRowIndex: 2, endRowIndex: 4, startColumnIndex: 0, endColumnIndex: 43 } });
  assert.equal(letters(43), "AQ");
  assert.ok(!context.Sheets.requests.some((request) => request.addTable && request.addTable.table.columnProperties),
    "no project-table create sends column properties");
  assert.ok(!context.Sheets.requests.some((request) => request.updateTable && request.updateTable.table.tableId === tableAt(spreadsheet, BT.Config.duplicateSheet, 1).tableId),
    "names taken from the header cells need no follow-up call");
  const table = tableAt(spreadsheet, BT.Config.duplicateSheet, 1);
  assert.deepEqual(table.columnProperties.map((column) => column.columnName), Array.from(BT.DuplicateLedger.headers()));
  assert.deepEqual(duplicates.getRange(3, 1, 1, 43).getValues()[0], Array.from(BT.DuplicateLedger.headers()));
  assert.ok(!BT.ProductionSetup.preview().summary.some((line) => /^(?:CREATE|UPDATE)_NATIVE_TABLE/.test(line)), "a second Setup has no native-table action");
  const row = Array.from(BT.DuplicateLedger.headers(), (header) => `SAMPLE ${header}`);
  BT.Tables.append(spreadsheet, "duplicates", [row]);
  assert.deepEqual(duplicates.getRange(4, 1, 1, 43).getValues()[0], row, "the first kept duplicate fills the blank body row");
  assert.equal(tableAt(spreadsheet, BT.Config.duplicateSheet, 1).range.endRowIndex, 4);
  BT.Tables.append(spreadsheet, "duplicates", [row]);
  assert.equal(tableAt(spreadsheet, BT.Config.duplicateSheet, 1).range.endRowIndex, 5, "the next one extends the table");
});

test("a created table whose Google-derived column names differ gets one names-only follow-up call", () => {
  const { BT, context, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
  spreadsheet.nativeTables = [];
  const batchUpdate = context.Sheets.Spreadsheets.batchUpdate;
  context.Sheets.Spreadsheets.batchUpdate = (body, id) => {
    const added = body.requests.find((request) => request.addTable && request.addTable.table.name === "Action history");
    if (added) added.addTable.table.columnProperties = BT.Tables.historyHeaders.map((_, index) => ({ columnIndex: index, columnName: `Column ${index + 1}` }));
    return batchUpdate(body, id);
  };
  const result = BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet));
  assert.deepEqual(plain(result.skippedTables), []);
  const followUps = context.Sheets.requests.filter((request) => request.updateTable);
  assert.equal(followUps.length, 1);
  assert.equal(followUps[0].updateTable.fields, "columnProperties");
  assert.ok(followUps[0].updateTable.table.columnProperties.every((column) => !column.columnType), "names only, no types");
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("a skipped native table alone (no blocked or failed ledger) still reports READY_WITH_ISSUES and PARTIAL", () => {
  const { context, BT, spreadsheet } = installation();
  spreadsheet.nativeTables = spreadsheet.nativeTables.filter((table) => table.name !== "Kept_duplicate_candidates");
  failAddTable(context, ["Kept duplicate candidates"]);
  const result = BT.ProductionSetup.apply();
  assert.equal(result.blocked, 0);
  assert.equal(result.failed, 0);
  assert.equal(result.skippedTables, 1);
  assert.equal(result.status, "READY_WITH_ISSUES", "a skipped native table by itself is still an issue");
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.equal(status.values[1][2], "PARTIAL", "the report outcome is not PASS just because no row is FAILED/BLOCKED");
});

test("a Alpha ledger failure does not erase a Duplicates native-table warning from the same report", () => {
  const { context, BT, spreadsheet } = installation({ ledgers: false });
  spreadsheet.nativeTables = spreadsheet.nativeTables.filter((table) => table.name !== "Kept_duplicate_candidates");
  failAddTable(context, ["Kept duplicate candidates"]);
  const normalizeLedger = BT.ProductionSetup.normalizeLedger;
  BT.ProductionSetup.normalizeLedger = (targetSpreadsheet, plan) => {
    if (plan.account.destinationTab === "Alpha") throw new Error("SIMULATED_LEDGER_FAILURE");
    return normalizeLedger(targetSpreadsheet, plan);
  };
  let result;
  try {
    result = BT.ProductionSetup.apply();
  } finally {
    BT.ProductionSetup.normalizeLedger = normalizeLedger;
  }
  assert.equal(result.failed, 1);
  assert.equal(result.skippedTables, 1);
  assert.equal(result.status, "READY_WITH_ISSUES");
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.ok(status.values.some((row) => row[0] === "Alpha" && row[1] === "FAILED"), "Alpha's failure is reported");
  assert.ok(status.values.some((row) => row[0] === "_Budget Tracker Duplicates / Kept duplicate candidates" && row[1] === "WARNING"),
    "the duplicates warning is not erased by Alpha's failure, in the same single report");
});

test("a later verifyUnrelated failure preserves the skipped-table warning and blocked-ledger row already found", () => {
  const { context, BT, spreadsheet } = installation({ production: true });
  failAddTable(context, ["Kept duplicate candidates"]);
  const verifyUnrelated = BT.ProductionSetup.verifyUnrelated;
  BT.ProductionSetup.verifyUnrelated = () => { throw new Error("UNRELATED_SHEET_CHANGED"); };
  let caught = null;
  try {
    BT.ProductionSetup.apply();
  } catch (error) {
    caught = error;
  }
  BT.ProductionSetup.verifyUnrelated = verifyUnrelated;
  assert.ok(caught, "apply throws when an unrelated sheet fails verification");
  assert.ok(caught.projectSheetWarnings.some((row) => row.status === "WARNING" && String(row.details).startsWith("NATIVE_TABLE_SKIPPED")),
    "the duplicates-table skip found earlier in this run is not lost");
  assert.ok(caught.projectSheetWarnings.some((row) => row.item === "Alpha" && row.status === "BLOCKED"),
    "the blocked-ledger row found earlier in this run is not lost");
  // A repeat Setup run that fails this late already has the workbook bound as the installation
  // from an earlier successful run; simulate that so Reporting.failure can locate the status sheet.
  BT.Util.bindInstallationSpreadsheet(spreadsheet);
  BT.Reporting.failure("Setup", caught);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.ok(status.values.some((row) => row[0] === "_Budget Tracker Duplicates / Kept duplicate candidates" && row[1] === "WARNING"), "warning survives into the final report");
  assert.ok(status.values.some((row) => row[0] === "Alpha" && row[1] === "BLOCKED"), "blocked ledger survives into the final report");
  assert.ok(status.values.some((row) => row[1] === "FAILED"), "the failure itself is also reported");
  assert.notEqual(status.values[1][2], "SETUP IN PROGRESS", "SETUP IN PROGRESS does not linger once the failure report is written");
  // The duplicates table is deliberately still skipped in this test; every other application table,
  // and the deliberately-skipped one's own plain range, remain intact despite the later failure.
  assert.equal(BT.Tables.get(spreadsheet, "duplicates").fallback, true);
  nativeKeys.filter((key) => key !== "duplicates").forEach((key) => {
    const definition = BT.Tables.definition(key);
    assert.ok(tableAt(spreadsheet, definition.sheetName, definition.startColumn), `${key} table exists`);
  });
  assert.doesNotThrow(() => BT.Setup.validateConfig(spreadsheet.getSheetByName(BT.Config.configSheet)));
});

test("project-sheet preview makes no workbook writes", () => {
  const { BT, spreadsheet } = installation({ production: true });
  const before = snapshot(spreadsheet);
  const preview = BT.ProductionSetup.preview();
  assert.ok(preview.actions.length > 0);
  assert.equal(snapshot(spreadsheet), before);
});

test("DEV-shaped Config keeps its tables and user settings; guide text is refreshed and Header Aliases is added", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  config.values.find((row) => row[0] === "gamma_depot")[3] = false;
  config.values[3][17] = false;
  config.getRange(4 + BT.SourceRegistry.defaultDetectionRules().length, 15, 1, 4).setValues([["northbank_checking", "ACCOUNT_LAST4", "11-1", true]]);
  spreadsheet.nativeTables.find((table) => table.name === "Detection_Rules").range.endRowIndex += 1;
  const tableIds = spreadsheet.nativeTables.filter((table) => table.range.sheetId === config.getSheetId()).map((table) => table.tableId).sort();
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.deepEqual(actionLines(plan), ["REPAIR_PROJECT_SHEET: _Budget Tracker Config", "UPDATE_NATIVE_TABLE: _Budget Tracker Config / Column Guide",
    "CREATE_NATIVE_TABLE: _Budget Tracker Config / Header Aliases"]);
  BT.ProjectSheets.apply(spreadsheet, plan);
  assertProjectSheetsComplete(BT, spreadsheet);
  const configuration = BT.Setup.validateConfig(config);
  assert.equal(configuration.accounts.gamma_depot.enabled, false);
  assert.equal(configuration.accounts.alpha.enabled, true);
  assert.equal(configuration.rules[0].enabled, false);
  assert.deepEqual(plain(configuration.rules.at(-1)), { sourceFormatId: "northbank_checking", evidenceType: "ACCOUNT_LAST4", evidenceValue: "11-1", enabled: true });
  const configTableIds = spreadsheet.nativeTables.filter((table) => table.range.sheetId === config.getSheetId()).map((table) => table.tableId);
  assert.ok(tableIds.every((tableId) => configTableIds.includes(tableId)), "arbitrary-named tables are kept");
  assert.equal(configTableIds.length, tableIds.length + 1, "only the Header Aliases table is added");
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("DEV-shaped Tracker and Duplicates are already current", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.deepEqual(plain(plan.sheets.map((sheet) => sheet.changed)), [true, false, false], "only the Config guide text differs");
  assert.equal(BT.Tables.values(spreadsheet, "review").length, 19);
  assert.equal(BT.Tables.values(spreadsheet, "log").length, 20);
  assert.equal(BT.Tables.values(spreadsheet, "log")[1][0], "SAMPLE Audit log 1");
  assert.equal(tableAt(spreadsheet, BT.Config.statusSheet, 7).name, "Action_history", "arbitrary names are kept");
});

test("DEV-shaped Duplicates keeps rows appended after its blank row", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  const duplicates = spreadsheet.getSheetByName(BT.Config.duplicateSheet);
  assert.equal(BT.ProjectSheets.plan(spreadsheet).sheets[2].changed, false);
  const row = Array.from(BT.DuplicateLedger.headers(), (header) => `SAMPLE ${header}`);
  duplicates.getRange(5, 1, 1, row.length).setValues([row]);
  spreadsheet.nativeTables.find((table) => table.name === "Kept_duplicate_candidates").range.endRowIndex = 5;
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.equal(plan.sheets[2].changed, true);
  BT.ProjectSheets.apply(spreadsheet, plan);
  assert.deepEqual(plain(BT.Tables.values(spreadsheet, "duplicates").slice(1)), [row]);
});

test("Duplicates columns reordered by a source-format change are migrated by header name", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  const duplicates = spreadsheet.getSheetByName(BT.Config.duplicateSheet);
  const current = Array.from(BT.DuplicateLedger.headers());
  const earlier = current.filter((header) => header !== "counterparty");
  earlier.splice(earlier.indexOf("time_zone") + 1, 0, "counterparty");
  assert.notDeepEqual(earlier, current);
  duplicates.getRange(3, 1, 1, earlier.length).setValues([earlier]);
  duplicates.getRange(4, 1, 1, earlier.length).setValues([earlier.map((header) => `SAMPLE ${header}`)]);
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.ok(actionLines(plan).includes("MIGRATE_PROJECT_TABLE: _Budget Tracker Duplicates / earlier duplicate columns"), JSON.stringify(actionLines(plan)));
  BT.ProjectSheets.apply(spreadsheet, plan);
  assert.deepEqual(plain(BT.Tables.values(spreadsheet, "duplicates").slice(1)), [current.map((header) => `SAMPLE ${header}`)], "each value follows its header");
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("one malformed application sheet is repaired while the others stay untouched", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  BT.ProjectSheets.apply(spreadsheet, BT.ProjectSheets.plan(spreadsheet));
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  status.getRange(3, 7, 1, 2).setValues([["Broken", "Header"]]);
  const config = JSON.stringify(spreadsheet.getSheetByName(BT.Config.configSheet).values);
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.deepEqual(plain(plan.sheets.map((sheet) => sheet.changed)), [false, true, false]);
  BT.ProjectSheets.apply(spreadsheet, plan);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.equal(JSON.stringify(spreadsheet.getSheetByName(BT.Config.configSheet).values), config);
});

test("a missing project sheet is created and a partial one is completed", () => {
  const { BT, spreadsheet } = installation({ ledgers: false });
  spreadsheet.sheets = spreadsheet.sheets.filter((sheet) => sheet.getName() !== BT.Config.duplicateSheet);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  spreadsheet.nativeTables = spreadsheet.nativeTables.filter((table) => table.range.sheetId !== status.getSheetId() || table.name !== "Import_review_cases");
  status.getRange(1, 14, 3, BT.Tables.reviewHeaders.length).clearContent();
  const plan = BT.ProjectSheets.plan(spreadsheet);
  const lines = actionLines(plan);
  assert.ok(lines.includes("CREATE_PROJECT_SHEET: _Budget Tracker Duplicates"));
  assert.ok(lines.includes("CREATE_NATIVE_TABLE: _Budget Tracker / Import review cases"));
  BT.ProjectSheets.apply(spreadsheet, plan);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.deepEqual(actionLines(BT.ProjectSheets.plan(spreadsheet)), []);
});

test("uninterpretable Config is rebuilt from discovery and reported as a rebuild", () => {
  const { BT, spreadsheet } = installation();
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  config.values = [["Something else entirely"]];
  spreadsheet.nativeTables = spreadsheet.nativeTables.filter((table) => table.range.sheetId !== config.getSheetId());
  const plan = BT.ProjectSheets.plan(spreadsheet);
  assert.ok(actionLines(plan).includes("REBUILD_PROJECT_SHEET: _Budget Tracker Config"));
  BT.ProjectSheets.apply(spreadsheet, plan);
  assert.equal(BT.Setup.validateConfig(config).accounts.alpha.enabled, true);
});

test("project sheets install even when every ledger is broken", () => {
  const { BT, spreadsheet, ledgers } = installation();
  ledgers.forEach(({ sheet }) => {
    sheet.values = [["Title"], ["Unknown", "Columns"], ["x", "y"]];
    sheet.formulas = [[], [], ["=1", ""]];
  });
  const ledgerValues = JSON.stringify(ledgers.map(({ sheet }) => sheet.values));
  const plan = BT.ProjectSheets.plan(spreadsheet);
  const metadata = BT.Tables.metadata(spreadsheet);
  Object.keys(plan.configuration.accounts).forEach((accountId) => {
    const account = Object.assign({ accountId }, plan.configuration.accounts[accountId]);
    assert.equal(BT.ProductionSetup.ledgerPlan(spreadsheet, account, plan.configuration, metadata).action, "REJECT", `${accountId} ledger is rejected`);
  });
  BT.ProjectSheets.apply(spreadsheet, plan);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.equal(BT.Setup.validateConfig(spreadsheet.getSheetByName(BT.Config.configSheet)).accounts.alpha.enabled, true, "user Enabled is preserved");
  assert.equal(JSON.stringify(ledgers.map(({ sheet }) => sheet.values)), ledgerValues);
});

test("confirmed Setup on the DEV-shaped workbook completes and a rerun is a no-op", () => {
  const { context, BT, spreadsheet, unrelated } = installation();
  const unrelatedBefore = JSON.stringify(unrelated.map((sheet) => [sheet.values, sheet.formulas]));
  assert.equal(BT.ProductionSetup.apply().status, "READY");
  assert.equal(context.backups, 1);
  assertProjectSheetsComplete(BT, spreadsheet);
  assert.equal(JSON.stringify(unrelated.map((sheet) => [sheet.values, sheet.formulas])), unrelatedBefore);
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [], JSON.stringify(Array.from(BT.ProductionSetup.preview().summary)));
  assert.equal(BT.ProductionSetup.apply().actions, 0);
  assert.equal(context.backups, 1);
});

test("a Header Aliases row added after Setup is kept by a repeat Setup, which makes no repairs", () => {
  const { context, BT, spreadsheet } = installation();
  assert.equal(BT.ProductionSetup.apply().status, "READY");
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  const column = BT.Tables.definition("headerAliases").startColumn;
  assert.equal(column, columnNumber("Y"));
  config.getRange(4, column, 1, 4).setValues([["wallet_4", "description", "merchant", true]]);
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [], "the alias row fits the table's blank body row");
  assert.equal(BT.ProductionSetup.apply().actions, 0);
  assert.equal(context.backups, 1);
  assert.deepEqual(plain(BT.Setup.validateConfig(config).headerAliases), [{ sourceFormatId: "wallet_4", expectedHeader: "description", alternateHeader: "merchant", enabled: true }]);
  assert.deepEqual(plain(BT.ProjectSheets.configuration(spreadsheet).configuration.headerAliases), plain(BT.Setup.validateConfig(config).headerAliases), "Setup re-reads the row");
});

// --- Production-shaped workbook: row-1 headers, arbitrary tables, Alpha without a table ---

function ledgerTable(spreadsheet, sheet) {
  return spreadsheet.nativeTables.filter((table) => table.range.sheetId === sheet.getSheetId());
}

test("Setup adopts already-tabled populated ledgers with zero mutation; the tableless one is blocked", () => {
  const { context, BT, spreadsheet, ledgers, unrelated } = installation({ production: true });
  const unrelatedBefore = JSON.stringify(unrelated.map((sheet) => [sheet.getName(), sheet.values, sheet.formulas]));
  const unrelatedTables = JSON.stringify(spreadsheet.nativeTables.filter((table) => unrelated.some((sheet) => sheet.getSheetId() === table.range.sheetId)));
  // Every ledger already has data. Setup must never restructure a populated ledger: no title row,
  // no rename, no audit-column append/backfill, no table create/extend — only Alpha (no pre-existing
  // native table in this fixture) is blocked; the other nine are adopted as-is.
  const ledgerBefore = ledgers.map(({ sheet }) => JSON.stringify([sheet.values, sheet.formulas, ledgerTable(spreadsheet, sheet)]));
  const result = BT.ProductionSetup.apply();
  assert.equal(result.status, "READY_WITH_ISSUES");
  assert.equal(result.blocked, 1, "only Alpha, for lacking a native table");
  assert.equal(context.backups, 1, "the project sheets still need creating");
  assertProjectSheetsComplete(BT, spreadsheet);
  ledgers.forEach(({ entry, sheet }, index) => {
    assert.equal(JSON.stringify([sheet.values, sheet.formulas, ledgerTable(spreadsheet, sheet)]), ledgerBefore[index],
      `${entry.name} is completely unchanged (adopted or blocked, never restructured)`);
  });
  assert.equal(JSON.stringify(unrelated.map((sheet) => [sheet.getName(), sheet.values, sheet.formulas])), unrelatedBefore);
  assert.equal(JSON.stringify(spreadsheet.nativeTables.filter((table) => unrelated.some((sheet) => sheet.getSheetId() === table.range.sheetId))), unrelatedTables);
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  const alphaRow = status.values.find((row) => row[0] === "Alpha" && row[1] === "BLOCKED");
  assert.ok(alphaRow, "Alpha reported as BLOCKED");
  assert.match(String(alphaRow[2]), /NATIVE_TABLE_REQUIRED/);
  assert.match(String(alphaRow[2]), /Alpha/);
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), ["LEDGER_BLOCKED: Alpha (NATIVE_TABLE_REQUIRED)"]);

  const workbookState = () => {
    const sheets = spreadsheet.getSheets().filter((sheet) => !sheet.getName().startsWith("_Budget Tracker"));
    return JSON.stringify({ sheets: sheets.map((sheet) => sheet.values), tables: spreadsheet.nativeTables.filter((table) => sheets.some((sheet) => sheet.getSheetId() === table.range.sheetId)) });
  };
  const firstRun = workbookState();
  const second = BT.ProductionSetup.apply();
  assert.equal(second.status, "READY_WITH_ISSUES");
  assert.equal(second.actions, 0);
  assert.equal(context.backups, 1, "a no-op rerun makes no backup");
  assert.equal(workbookState(), firstRun, "second run changes no ledger or unrelated sheet");
  assert.ok(status.values.some((row) => row.includes("No repairs required")), "rerun reports no repairs required");
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), ["LEDGER_BLOCKED: Alpha (NATIVE_TABLE_REQUIRED)"], "reporting the no-op is itself stable");
});

test("Alpha regression: a native table manually created over its existing range is adopted with zero mutation, and a rerun is a no-op", () => {
  const { context, BT, spreadsheet, ledgers } = installation({ production: true });
  const alpha = ledgers.find(({ entry }) => entry.name === "Alpha").sheet;
  const ledgerValues = () => JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, sheet.formulas]));
  const ledgersBefore = ledgerValues();

  const blocked = BT.ProductionSetup.apply();
  assert.equal(blocked.status, "READY_WITH_ISSUES");
  assert.equal(blocked.blocked, 1);
  assert.equal(context.backups, 1, "creating the project sheets");

  // The user manually converts Alpha's existing range to a native Google Sheets table.
  spreadsheet.nativeTables.push({
    tableId: "alpha-manual-table", name: "Table1",
    range: { sheetId: alpha.getSheetId(), startRowIndex: 0, endRowIndex: alpha.getLastRow(), startColumnIndex: 0, endColumnIndex: 5 },
    columnProperties: alpha.values[0].map((header, index) => ({ columnIndex: index, columnName: header }))
  });
  const before = JSON.stringify([alpha.values, alpha.formulas]);

  const adopted = BT.ProductionSetup.apply();
  assert.equal(adopted.status, "READY");
  assert.equal(adopted.blocked, 0);
  assert.equal(context.backups, 1, "adopting an already-covering table needs no backup");
  assert.equal(JSON.stringify([alpha.values, alpha.formulas]), before, "Alpha is adopted with zero structural change");
  const table = ledgerTable(spreadsheet, alpha)[0];
  assert.equal(table.tableId, "alpha-manual-table", "the table's own name and identity are preserved, not recreated");
  assert.equal(table.name, "Table1");

  // Action history grows by one row on every run, including a no-op; exclude the status sheet's
  // own tables (which include that growing history table) from the "nothing else changed" check.
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  const otherTables = () => spreadsheet.nativeTables.filter((entry) => entry.range.sheetId !== status.getSheetId());
  const before2 = JSON.stringify([alpha.values, alpha.formulas, otherTables()]);
  const rerun = BT.ProductionSetup.apply();
  assert.equal(rerun.status, "READY");
  assert.equal(rerun.actions, 0);
  assert.equal(context.backups, 1, "no additional backup on the no-op rerun");
  assert.equal(JSON.stringify([alpha.values, alpha.formulas, otherTables()]), before2);
  assert.equal(ledgerValues(), ledgersBefore, "every ledger, Alpha included, is byte-for-byte unchanged across all three runs");
  const history = BT.Tables.values(spreadsheet, "history").slice(1);
  assert.equal(history.filter((row) => row[1] === "Setup").length, 3, "each run's Action history row is on _Budget Tracker");
  assert.equal(ledgers.some(({ sheet }) => sheet.values.some((row) => row.includes("Setup"))), false, "no Action history row landed on a ledger");
});

test("project-table appends past the blank body rows stay on _Budget Tracker and extend its native tables", () => {
  const { context, BT, spreadsheet, ledgers } = installation({ production: true });
  BT.ProductionSetup.apply();
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  const ledgersBefore = JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, ledgerTable(spreadsheet, sheet)]));
  const sent = context.Sheets.requests.length;

  const rows = Array.from({ length: 5 }, (_, index) => [`2026-09-27T00:00:0${index}Z`, `SAMPLE action ${index}`, "PASS", "", "", ""]);
  BT.Tables.append(spreadsheet, "history", rows);
  const history = BT.Tables.values(spreadsheet, "history");
  assert.deepEqual(history.slice(-5), rows, "every appended row is in Action history, in order");
  const historyTable = tableAt(spreadsheet, BT.Config.statusSheet, BT.Tables.definition("history").startColumn);
  assert.equal(historyTable.range.endRowIndex, 2 + history.length, "the native table covers every appended row");

  const writes = context.Sheets.requests.slice(sent);
  assert.equal(writes.some((request) => request.appendCells), false);
  writes.forEach((request) => {
    const range = request.updateCells ? request.updateCells.range : request.updateTable.table.range;
    assert.equal(range.sheetId, status.getSheetId(), "every write names the tracker sheet");
  });
  assert.equal(JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, ledgerTable(spreadsheet, sheet)])), ledgersBefore, "no ledger is touched");
});

test("review cases beyond the table's blank rows are all recorded on _Budget Tracker and counted as open", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  BT.ProductionSetup.apply();
  const ledgersBefore = JSON.stringify(ledgers.map(({ sheet }) => sheet.values));
  const openBefore = BT.Review.openCount();
  const findings = Array.from({ length: 6 }, (_, index) => ({ sheet: "Gamma Depot", severity: "ERROR", code: "BLANK_HEADER",
    details: `Column ${index + 7}`, rows: [], scope: `Gamma Depot column ${index + 7}` }));
  const keys = BT.Review.recordFindings("Workbook Health", findings);
  assert.equal(new Set(keys).size, 6);
  const review = BT.Tables.values(spreadsheet, "review");
  keys.forEach((key) => assert.ok(review.some((row) => row[0] === key), `case ${key} is in Import review cases`));
  const state = BT.Tables.reviewHeaders.indexOf("State");
  assert.equal(BT.Review.openCount(), review.slice(1).filter((row) => row[state] === "OPEN").length);
  assert.equal(BT.Review.openCount(), openBefore + 6);
  const reviewTable = tableAt(spreadsheet, BT.Config.statusSheet, BT.Tables.definition("review").startColumn);
  assert.ok(reviewTable.range.endRowIndex >= 2 + review.length);
  assert.equal(JSON.stringify(ledgers.map(({ sheet }) => sheet.values)), ledgersBefore);
});

function gammaLedger(spreadsheet, ledgers) {
  const { sheet, account } = ledgers.find(({ entry }) => entry.name === "Gamma Depot");
  return { sheet, account, table: ledgerTable(spreadsheet, sheet)[0] };
}

test("a ledger is only its native table: separated content is ignored and touching content blocks it", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  const gamma = gammaLedger(spreadsheet, ledgers);
  const width = gamma.table.range.endColumnIndex;
  const last = gamma.table.range.endRowIndex;
  // An unrelated block after one blank column (with its own blank "header" cells), and a note after one blank row.
  gamma.sheet.getRange(1, width + 2, 3, 2).setValues([["", "SAMPLE side note"], ["SAMPLE 1", ""], ["", "SAMPLE 2"]]);
  gamma.sheet.getRange(last + 2, 1, 1, 2).setValues([["SAMPLE below", "SAMPLE"]]);
  const before = JSON.stringify(gamma.sheet.values);

  const region = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId);
  assert.equal(region.issue, null);
  assert.equal(region.headers.length, width, "only the table's columns are ledger headers");
  assert.equal(region.body.length, last - 1, "only the table's rows are ledger rows");
  BT.ProductionSetup.apply();
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), ["LEDGER_BLOCKED: Alpha (NATIVE_TABLE_REQUIRED)"]);
  assert.equal(JSON.stringify(gamma.sheet.values), before, "Gamma and the separated content are unchanged");
  const health = BT.HealthAudit.scan().findings;
  assert.equal(JSON.stringify(health.filter((finding) => finding.sheet === "Gamma Depot")), "[]",
    "separated content raises no BLANK_HEADER or unknown-column findings");
  assert.equal(health.filter((finding) => finding.severity !== "INFO").map((finding) => `${finding.sheet}/${finding.code}`).join(), "Alpha/NATIVE_TABLE_REQUIRED",
    "no audit-column, blank-column, or Data Through noise on untouched populated ledgers");

  const blocked = "LEDGER_BLOCKED: Gamma Depot (ADJACENT_LEDGER_CONTENT)";
  gamma.sheet.getRange(2, width + 1, 1, 1).setValues([["SAMPLE touching right"]]);
  assert.ok(BT.ProductionSetup.preview().summary.includes(blocked), "content beside the right edge blocks the ledger");
  assert.ok(BT.HealthAudit.scan().findings.some((finding) => finding.sheet === "Gamma Depot" && finding.code === "ADJACENT_LEDGER_CONTENT"));
  gamma.sheet.getRange(2, width + 1, 1, 1).setValues([[""]]);
  gamma.sheet.getRange(last + 1, 1, 1, 1).setValues([["SAMPLE touching below"]]);
  assert.ok(BT.ProductionSetup.preview().summary.includes(blocked), "content directly below blocks the ledger");
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  BT.ProductionSetup.apply();
  const row = status.values.find((candidate) => candidate[0] === "Gamma Depot" && candidate[1] === "BLOCKED");
  assert.match(String(row[2]), /ADJACENT_LEDGER_CONTENT/);
});

test("Import appends inside the ledger table, extends it only over blank rows, and never touches separated content", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  BT.ProductionSetup.apply();
  const text = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "fixtures", "gamma.csv"), "utf8");
  BT.DriveInbox.list = () => [{ id: "file-1", name: "gamma.csv", safeName: "gamma.csv", hash: "c".repeat(64), text, file: {} }];
  BT.DriveInbox.moveProcessed = () => {};
  const gamma = gammaLedger(spreadsheet, ledgers);
  const lastData = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId).lastDataRow;
  gamma.table.range.endRowIndex = lastData;

  // Separated by one blank row, but inside the rows this import needs: fails before any write.
  gamma.sheet.getRange(lastData + 2, 1, 1, 1).setValues([["SAMPLE unrelated"]]);
  const before = JSON.stringify(gamma.sheet.values);
  const newRows = BT.ImportController.analyze().newRows;
  assert.ok(newRows >= 2, "the import must reach the separated row");
  const failed = BT.ImportController.importApproved(true);
  assert.equal(failed.results[0].status, "FAILED");
  assert.equal(failed.results[0].reason, "ADJACENT_LEDGER_CONTENT");
  assert.equal(JSON.stringify(gamma.sheet.values), before, "nothing was written");
  assert.equal(gamma.table.range.endRowIndex, lastData);

  // Moved clear of the rows it needs: the import extends the table over blank rows only.
  gamma.sheet.getRange(lastData + 2, 1, 1, 1).setValues([[""]]);
  const farRow = lastData + newRows + 2;
  gamma.sheet.getRange(farRow, 1, 1, 1).setValues([["SAMPLE unrelated"]]);
  BT.ImportController.analyze();
  const imported = BT.ImportController.importApproved(true);
  assert.equal(imported.results[0].status, "SUCCESS", JSON.stringify(imported.results[0]));
  assert.equal(gamma.table.range.endRowIndex, lastData + newRows, "the table grows over exactly the written rows");
  assert.equal(gamma.sheet.values[farRow - 1][0], "SAMPLE unrelated");
  assert.ok(gamma.sheet.values[farRow - 2].every((value) => value === ""), "the separating row stays blank");

  BT.ImportController.analyze();
  const repeat = BT.ImportController.importApproved(true);
  assert.equal(repeat.results[0].newCount || 0, 0, "a repeat import adds no rows");
  assert.equal(gamma.table.range.endRowIndex, lastData + newRows);
});

test("Privacy Check writes only the exposed cells inside the ledger table, and a formula exposure fails closed", () => {
  const { context, BT, spreadsheet, ledgers } = installation({ production: true });
  BT.ProductionSetup.apply();
  const delta = ledgers.find(({ entry }) => entry.name === "Delta").sheet;
  const width = ledgerTable(spreadsheet, delta)[0].range.endColumnIndex;
  const account = delta.values[0].indexOf("Account Number");
  assert.notEqual(account, -1);
  delta.values[1][account] = "1234567890123456";
  delta.getRange(1, width + 2, 2, 1).setValues([["SAMPLE Z26-7111111-1"], ["account 1234567890123456"]]);
  delta.formulas = [[], [], ["=A2"]];
  const expected = JSON.parse(JSON.stringify(delta.values));
  expected[1][account] = "3456";
  const backups = context.backups;

  const first = BT.Sanitizer.privacyCheck();
  assert.equal(first.repairedCells, 1);
  assert.equal(first.blocked, 1, "Alpha (no native table) is skipped and reported, not repaired and not fatal");
  assert.ok(spreadsheet.getSheetByName(BT.Config.statusSheet).values.some((row) => row[0] === "Alpha" && row[1] === "BLOCKED"));
  assert.equal(context.backups, backups + 1, "one pre-change backup before the write");
  assert.equal(JSON.stringify(delta.values), JSON.stringify(expected), "only the exposed cell changed; the separated content and the formula row are untouched");
  assert.equal(delta.formulas[2][0], "=A2");
  const second = BT.Sanitizer.privacyCheck();
  assert.equal(second.repairedCells, 0);
  assert.equal(context.backups, backups + 1, "a clean rerun makes no backup");

  delta.values[3][account] = "9876543210987654";
  delta.formulas[3] = Array(width).fill("");
  delta.formulas[3][account] = "=\"9876543210987654\"";
  const before = JSON.stringify(delta.values);
  assert.throws(() => BT.Sanitizer.privacyCheck(), /PRIVACY_FORMULA_TARGET_UNSUPPORTED: Delta row 4/);
  assert.equal(JSON.stringify(delta.values), before);
  assert.equal(context.backups, backups + 1, "no backup or write when the exposure is a formula");
});

test("an unmapped ledger header on a populated ledger is tolerated and left untouched", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  const beta = ledgers.find(({ entry }) => entry.name === "Beta Skyline").sheet;
  beta.values.forEach((row, index) => row.splice(2, 0, index === 0 ? "My Notes" : `SAMPLE note ${index}`));
  spreadsheet.nativeTables.find((table) => table.name === "Beta_Skyline_CC_table").range.endColumnIndex += 1;
  spreadsheet.nativeTables.find((table) => table.name === "Beta_Skyline_CC_table").columnProperties.splice(2, 0, { columnIndex: 2, columnName: "My Notes" });
  const result = BT.ProductionSetup.apply();
  assert.equal(result.blocked, 1, "only Alpha, for lacking a native table");
  assert.equal(beta.getLastRow(), 4, "no title row inserted");
  assert.deepEqual(beta.values[0].slice(0, 4), ["Transaction Date", "Post Date", "My Notes", "Description"], "header row untouched");
  assert.equal(beta.values[1][2], "SAMPLE note 1", "data row untouched");
});

test("a recognized alias header on a populated ledger is left as-is, not renamed", () => {
  const { BT, ledgers } = installation({ production: true });
  const delta = ledgers.find(({ entry }) => entry.name === "Delta").sheet;
  delta.values[0][0] = "Date";
  const result = BT.ProductionSetup.apply();
  assert.equal(result.blocked, 1, "Alpha is still independently blocked");
  assert.equal(delta.values[0][0], "Date", "populated ledger header is never renamed");
  assert.equal(delta.values[1][0], "04/01/2026", "data rows untouched");
});

test("an ambiguous ledger header rejects only that ledger, and other ledgers are still evaluated independently", () => {
  const { BT, context, spreadsheet, ledgers } = installation({ production: true });
  const gamma = ledgers.find(({ entry }) => entry.name === "Gamma Depot");
  const ambiguous = Object.assign({}, BT.SourceRegistry.bySourceFormatId("gamma_depot"));
  ambiguous.headerAliases = { Status: ["Member Name"] };
  const resolved = BT.SourceRegistry.resolved;
  BT.SourceRegistry.resolved = (configuration) => resolved(configuration).map((adapter) => adapter.sourceFormatId === "gamma_depot" ? Object.freeze(ambiguous) : adapter);
  const before = JSON.stringify([gamma.sheet.values, ledgerTable(spreadsheet, gamma.sheet)]);
  const result = BT.ProductionSetup.apply();
  assert.equal(result.rejected, 2, "Gamma (ambiguous) plus Alpha (blocked) both count as rejected ledgers");
  assert.equal(result.blocked, 1, "Alpha is independently blocked as NATIVE_TABLE_REQUIRED");
  assert.equal(context.backups, 1);
  assert.equal(JSON.stringify([gamma.sheet.values, ledgerTable(spreadsheet, gamma.sheet)]), before, "rejected ledger unchanged");
  assert.ok(spreadsheet.getSheetByName(BT.Config.statusSheet).values.some((row) => row[0] === "Gamma Depot" && row[1] === "REJECTED"));
  const beta = ledgers.find(({ entry }) => entry.name === "Beta Skyline").sheet;
  assert.equal(beta.values[0][0], "Transaction Date", "already-tabled ledgers are still evaluated and adopted, untouched");
});

test("a legacy basic filter blocks only that ledger, unmutated, and Setup reports READY_WITH_ISSUES", () => {
  const { BT, context, spreadsheet, ledgers } = installation({ production: true });
  const alpha = ledgers.find(({ entry }) => entry.name === "Alpha").sheet;
  const delta = ledgers.find(({ entry }) => entry.name === "Delta").sheet;
  alpha.basicFilter = {};
  delta.basicFilter = {};
  const alphaBefore = JSON.stringify([alpha.values, ledgerTable(spreadsheet, alpha)]);
  const deltaBefore = JSON.stringify([delta.values, ledgerTable(spreadsheet, delta)]);

  const result = BT.ProductionSetup.apply();

  assert.equal(result.status, "READY_WITH_ISSUES");
  assert.equal(result.blocked, 2, "the filter check wins even though Alpha also lacks a native table");
  assert.equal(context.backups, 1, "the project sheets still need creating");
  assert.equal(JSON.stringify([alpha.values, ledgerTable(spreadsheet, alpha)]), alphaBefore, "Alpha unchanged");
  assert.equal(JSON.stringify([delta.values, ledgerTable(spreadsheet, delta)]), deltaBefore, "Delta unchanged");

  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  ["Alpha", "Delta"].forEach((name) => {
    const row = status.values.find((candidate) => candidate[0] === name && candidate[1] === "BLOCKED");
    assert.ok(row, `${name} reported as BLOCKED`);
    assert.match(String(row[2]), /LEGACY_FILTER_PRESENT/);
    assert.match(String(row[2]), new RegExp(name));
  });

  const gamma = ledgers.find(({ entry }) => entry.name === "Gamma Depot").sheet;
  assert.equal(gamma.values[0][0], "Status", "Gamma Depot is still evaluated and adopted, untouched");
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [
    "LEDGER_BLOCKED: Alpha (LEGACY_FILTER_PRESENT)", "LEDGER_BLOCKED: Delta (LEGACY_FILTER_PRESENT)"
  ]);
});

test("a formula in a ledger body is preserved rather than rejected", () => {
  const { BT, ledgers } = installation({ production: true });
  const shade = ledgers.find(({ entry }) => entry.name === "NorthBank Shade CC").sheet;
  shade.formulas = [[], ["", "", "", "", "=1"]];
  const result = BT.ProductionSetup.apply();
  assert.equal(result.blocked, 1, "only Alpha, for lacking a native table");
  assert.equal(shade.formulas[1][4], "=1", "no title row shift; the formula stays at its original row");
});

test("after production Setup, Analyze and Import write a supported file into its ledger", () => {
  const { context, BT, spreadsheet } = installation({ production: true });
  BT.ProductionSetup.apply();
  const text = fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "fixtures", "gamma.csv"), "utf8");
  BT.DriveInbox.list = () => [{ id: "file-1", name: "gamma.csv", safeName: "gamma.csv", hash: "a".repeat(64), text, file: {} }];
  BT.DriveInbox.moveProcessed = () => {};
  const gamma = spreadsheet.getSheetByName("Gamma Depot");
  const before = gamma.getLastRow();
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.ready, 1);
  assert.ok(analysis.newRows > 0);
  const imported = BT.ImportController.importApproved(true);
  assert.equal(imported.results[0].status, "SUCCESS", JSON.stringify(imported.results[0]));
  assert.equal(gamma.getLastRow(), before + analysis.newRows);
  assert.equal(context.backups, 2, "setup and import each made one backup");
  const log = BT.Tables.values(spreadsheet, "log");
  assert.equal(log[log.length - 1][BT.Setup.logHeaders.indexOf("Status")], "SUCCESS");
  assert.equal(log[log.length - 1][BT.Setup.logHeaders.indexOf("Destination Tab")], "Gamma Depot");
});

// --- Import approval: Analyze stores the token last; Import accepts it unchanged ---

function fixtureText(name) {
  return fs.readFileSync(path.join(path.dirname(fileURLToPath(import.meta.url)), "fixtures", name), "utf8");
}

function approvalInstallation() {
  const installed = installation({ production: true });
  installed.BT.ProductionSetup.apply();
  installed.moved = { processed: [], rejected: [] };
  installed.BT.DriveInbox.moveProcessed = (file) => { installed.moved.processed.push(file.name); };
  installed.BT.DriveInbox.moveRejected = (file) => { installed.moved.rejected.push(file.name); };
  const plan = installed.BT.ImportController.plan;
  installed.plans = 0;
  installed.BT.ImportController.plan = (...args) => {
    installed.plans += 1;
    return plan(...args);
  };
  installed.approval = () => installed.BT.Util.getScriptProperties().getProperty(installed.BT.Config.approvalPlanProperty);
  return installed;
}

const gammaFile = () => ({ id: "file-a", name: "gamma.csv", safeName: "gamma.csv", hash: "a".repeat(64), text: fixtureText("gamma.csv"), file: { name: "gamma.csv" } });
const ambiguousFile = () => ({ id: "file-b", name: "export.csv", safeName: "export.csv", hash: "b".repeat(64), text: fixtureText("shade-sample.csv"), file: { name: "export.csv" } });

test("Analyze then Import immediately executes the stored plan without planning again", () => {
  const installed = approvalInstallation();
  const { context, BT, spreadsheet, approval } = installed;
  BT.DriveInbox.list = () => [gammaFile()];
  const gamma = spreadsheet.getSheetByName("Gamma Depot");
  const before = gamma.getLastRow();
  const historyBefore = BT.Tables.values(spreadsheet, "history").length;
  const analysis = BT.ImportController.analyze();
  assert.ok(analysis.newRows > 0);
  assert.ok(BT.Tables.values(spreadsheet, "history").length > historyBefore, "analysis wrote its report and history");
  assert.equal(JSON.parse(approval()).hash, analysis.approval);
  assert.equal(installed.plans, 1);
  const existingIdentity = BT.LedgerWriter.existingIdentity;
  const reconcile = BT.Identity.reconcile;
  const inspect = BT.LedgerWriter.inspect;
  BT.LedgerWriter.existingIdentity = () => assert.fail("Import must not reconstruct historical identity");
  BT.Identity.reconcile = () => assert.fail("Import must not reconcile");
  BT.LedgerWriter.inspect = () => assert.fail("Import must not reread whole ledgers");
  const imported = BT.ImportController.importApproved(true);
  BT.LedgerWriter.existingIdentity = existingIdentity;
  BT.Identity.reconcile = reconcile;
  BT.LedgerWriter.inspect = inspect;
  assert.equal(imported.results[0].status, "SUCCESS", JSON.stringify(imported.results[0]));
  assert.equal(installed.plans, 1, "Import never calls ImportController.plan()");
  assert.equal(approval(), null, "Import consumes the approval");
  assert.equal(gamma.getLastRow(), before + analysis.newRows);
  assert.equal(context.backups, 2, "setup and import each made one backup");
});

test("a PARTIAL analysis imports the ready file and rejects the ambiguous one without an approval error", () => {
  const { BT, spreadsheet, moved } = approvalInstallation();
  BT.DriveInbox.list = () => [gammaFile(), ambiguousFile()];
  const gamma = spreadsheet.getSheetByName("Gamma Depot");
  const before = gamma.getLastRow();
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.ready, 1);
  assert.equal(analysis.rejected, 1);
  const tracker = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.ok(tracker.values.some((row) => row.includes("PARTIAL")), "analysis reports PARTIAL");
  const imported = BT.ImportController.importApproved(true);
  const byName = Object.fromEntries(imported.results.map((result) => [result.fileName, result]));
  assert.equal(byName["gamma.csv"].status, "SUCCESS", JSON.stringify(imported.results));
  assert.equal(byName["export.csv"].status, "REJECTED");
  assert.equal(byName["export.csv"].reason, "AMBIGUOUS_SOURCE");
  assert.equal(gamma.getLastRow(), before + analysis.newRows);
  assert.deepEqual(moved.rejected, ["export.csv"]);
});

test("a file added to the Inbox after analysis is not imported and stays for the next analysis", () => {
  const { BT, spreadsheet, moved } = approvalInstallation();
  const files = [gammaFile()];
  BT.DriveInbox.list = () => files.slice();
  const analysis = BT.ImportController.analyze();
  files.push({ ...ambiguousFile(), file: { name: "late.csv" } });
  const gamma = spreadsheet.getSheetByName("Gamma Depot");
  const before = gamma.getLastRow();
  const imported = BT.ImportController.importApproved(true);
  assert.deepEqual(plain(imported.results.map((result) => [result.fileName, result.status])), [["gamma.csv", "SUCCESS"]]);
  assert.equal(gamma.getLastRow(), before + analysis.newRows);
  assert.deepEqual(moved.rejected, [], "the late file is untouched");
});

const laterGammaFile = () => ({ id: "file-c", name: "gamma-later.csv", safeName: "gamma-later.csv", hash: "c".repeat(64),
  text: ["Status,Date,Description,Debit,Credit,Member Name", "Cleared,05/20/2026,SAMPLE LATER STORE,12.34,,SAMPLE MEMBER"].join("\n"), file: { name: "gamma-later.csv" } });

test("a changed approved file is left in the Inbox and blocks the later files for its ledger only", () => {
  const { context, BT, spreadsheet, moved } = approvalInstallation();
  const beta = { id: "file-d", name: "beta.csv", safeName: "beta.csv", hash: "d".repeat(64), text: fixtureText("beta.csv"), file: { name: "beta.csv" } };
  const files = [gammaFile(), ambiguousFile(), laterGammaFile(), beta];
  BT.DriveInbox.list = () => files.slice();
  BT.ImportController.analyze();
  files[0] = { ...gammaFile(), hash: "e".repeat(64) };
  const gamma = spreadsheet.getSheetByName("Gamma Depot");
  const before = gamma.getLastRow();
  const betaSheet = spreadsheet.getSheetByName("Beta Skyline");
  const betaBefore = betaSheet.getLastRow();
  const backups = context.backups;
  const imported = BT.ImportController.importApproved(true);
  const byName = Object.fromEntries(imported.results.map((result) => [result.fileName, result]));
  assert.equal(byName["gamma.csv"].status, "BLOCKED");
  assert.equal(byName["gamma.csv"].reason, "IMPORT_APPROVAL_STALE_FILE");
  assert.equal(byName["gamma-later.csv"].status, "DEPENDENT_FILE_BLOCKED", "a later file for the same ledger depends on the changed one");
  assert.equal(byName["gamma-later.csv"].reason, "EARLIER_LEDGER_FILE_BLOCKED");
  assert.equal(byName["export.csv"].status, "REJECTED");
  assert.equal(byName["beta.csv"].status, "SUCCESS", "another ledger still imports");
  assert.equal(gamma.getLastRow(), before, "nothing is written to the dependent ledger");
  assert.ok(betaSheet.getLastRow() > betaBefore);
  assert.deepEqual(moved.processed, ["beta.csv"], "the changed and dependent files are not moved");
  assert.equal(context.backups, backups + 1);
  const log = BT.Tables.values(spreadsheet, "log");
  assert.ok(log.some((row) => row[BT.Setup.logHeaders.indexOf("Status")] === "BLOCKED" && row[BT.Setup.logHeaders.indexOf("Reason")] === "IMPORT_APPROVAL_STALE_FILE"));
  assert.ok(log.some((row) => row[BT.Setup.logHeaders.indexOf("Status")] === "DEPENDENT_FILE_BLOCKED" && row[BT.Setup.logHeaders.indexOf("Reason")] === "EARLIER_LEDGER_FILE_BLOCKED"));
});

test("an overlapping later file is not imported without the changed earlier file, so no transaction is lost", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  // A holds X and Y; B holds Y and Z. Analyze plans A = X,Y and B = Z only.
  const overlapping = { id: "file-c", name: "gamma-overlap.csv", safeName: "gamma-overlap.csv", hash: "c".repeat(64),
    text: fixtureText("gamma.csv").trimEnd() + "\nCleared,05/20/2026,SAMPLE LATER STORE,12.34,,SAMPLE MEMBER", file: { name: "gamma-overlap.csv" } };
  const files = [gammaFile(), overlapping];
  BT.DriveInbox.list = () => files.slice();
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.newRows, 3, "the overlapping file plans only Z");
  files[0] = { ...gammaFile(), hash: "e".repeat(64) };
  const gamma = gammaLedger(spreadsheet, ledgers);
  const before = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId).lastDataRow;
  const imported = BT.ImportController.importApproved(true);
  assert.deepEqual(plain(imported.results.map((result) => [result.fileName, result.status])),
    [["gamma.csv", "BLOCKED"], ["gamma-overlap.csv", "DEPENDENT_FILE_BLOCKED"]]);
  assert.equal(BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId).lastDataRow, before, "Z alone is not written without Y");
});

test("a changed ledger blocks only its own files; another ledger still imports", () => {
  const { context, BT, spreadsheet, ledgers, moved } = approvalInstallation();
  const beta = { id: "file-d", name: "beta.csv", safeName: "beta.csv", hash: "d".repeat(64), text: fixtureText("beta.csv"), file: { name: "beta.csv" } };
  BT.DriveInbox.list = () => [gammaFile(), beta];
  BT.ImportController.analyze();
  const gamma = gammaLedger(spreadsheet, ledgers);
  const target = BT.ImportApproval.load().targets["Gamma Depot"];
  gamma.sheet.getRange(target.lastDataRow + 1, 1, 1, 1).setValues([["Cleared"]]);
  const gammaBefore = JSON.stringify(gamma.sheet.values);
  const betaSheet = spreadsheet.getSheetByName("Beta Skyline");
  const betaBefore = betaSheet.getLastRow();
  const backups = context.backups;
  const imported = BT.ImportController.importApproved(true);
  const byName = Object.fromEntries(imported.results.map((result) => [result.fileName, result]));
  assert.equal(byName["gamma.csv"].status, "BLOCKED");
  assert.equal(byName["gamma.csv"].reason, "IMPORT_APPROVAL_STALE_TARGET");
  assert.equal(byName["beta.csv"].status, "SUCCESS");
  assert.equal(JSON.stringify(gamma.sheet.values), gammaBefore, "nothing is written to the changed ledger");
  assert.ok(betaSheet.getLastRow() > betaBefore);
  assert.deepEqual(moved.processed, ["beta.csv"]);
  assert.equal(context.backups, backups + 1);
});

test("every stale file and ledger is classified before the backup: all stale means no backup", () => {
  const { context, BT, spreadsheet } = approvalInstallation();
  const files = [gammaFile()];
  BT.DriveInbox.list = () => files.slice();
  BT.ImportController.analyze();
  files[0] = { ...gammaFile(), hash: "e".repeat(64) };
  const before = snapshot(spreadsheet);
  const backups = context.backups;
  const imported = BT.ImportController.importApproved(true);
  assert.equal(imported.results[0].reason, "IMPORT_APPROVAL_STALE_FILE");
  assert.equal(imported.backupId, null);
  assert.equal(context.backups, backups, "no backup when nothing will be written");
  const ledgerSheets = (value) => JSON.parse(value).sheets.filter(([name]) => !name.startsWith("_Budget Tracker"));
  assert.deepEqual(ledgerSheets(snapshot(spreadsheet)), ledgerSheets(before), "no ledger changed");
});

test("two ready files for one ledger append in sequence without overwriting and advance Data Through", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  const later = "Status,Date,Description,Debit,Credit,Member Name\nCleared,05/20/2026,SAMPLE LATER STORE,12.34,,SAMPLE MEMBER\nCleared,05/21/2026,SAMPLE LATER REFUND,,5.00,SAMPLE MEMBER";
  BT.DriveInbox.list = () => [gammaFile(), { id: "file-c", name: "gamma-later.csv", safeName: "gamma-later.csv", hash: "c".repeat(64), text: later, file: { name: "gamma-later.csv" } }];
  const gamma = gammaLedger(spreadsheet, ledgers);
  const before = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId).lastDataRow;
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.ready, 2);
  assert.equal(analysis.newRows, 4);
  const imported = BT.ImportController.importApproved(true);
  assert.deepEqual(plain(imported.results.map((result) => result.status)), ["SUCCESS", "SUCCESS"], JSON.stringify(imported.results));
  const region = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId);
  assert.equal(region.lastDataRow, before + 4, "both files' rows are present");
  const description = region.headers.indexOf("Description");
  const written = region.body.slice(before - 1, before + 3).map((row) => row[description]);
  assert.deepEqual(plain(written), ["SAMPLE STORE", "SAMPLE PAYMENT", "SAMPLE LATER STORE", "SAMPLE LATER REFUND"], "the second file starts below the first");
  assert.equal(imported.results[1].affectedRows, `Gamma Depot rows ${before + 3}-${before + 4}`);
  assert.equal(imported.results[1].dataThrough, "2026-05-21");
  assert.equal(BT.Util.getScriptProperties().getProperty(BT.Config.dataThroughPrefix + gamma.account.stableLedgerKey), "2026-05-21");
});

test("Analyze and Import each emit one privacy-safe BT_PERF summary without changing results", () => {
  const untimed = approvalInstallation();
  untimed.BT.DriveInbox.list = () => [gammaFile()];
  const withoutApproval = (analysis) => JSON.stringify({ ...analysis, approval: typeof analysis.approval });
  const expected = withoutApproval(untimed.BT.ImportController.analyze());

  const { context, BT } = approvalInstallation();
  const lines = [];
  context.console = { log: (line) => lines.push(line) };
  BT.DriveInbox.list = () => [gammaFile()];
  assert.equal(withoutApproval(BT.ImportController.analyze()), expected, "timing does not alter the analysis (the approval hash differs only by mock sheet IDs)");
  BT.ImportController.importApproved(true);
  assert.throws(() => BT.ImportController.importApproved(true), /IMPORT_APPROVAL_MISSING/, "timing does not alter failures");
  assert.equal(lines.length, 3, "one summary per operation, including the failed one");
  const summaries = lines.map((line) => {
    assert.match(line, /^BT_PERF \{/);
    return JSON.parse(line.slice("BT_PERF ".length));
  });
  assert.deepEqual(summaries.map((summary) => summary.operation), ["Analyze", "Import", "Import"]);
  assert.ok(["csvAnalysis", "ledgerInspection", "historicalIdentity", "reconciliation", "reviewReport"].every((phase) => phase in summaries[0].phasesMs));
  assert.equal(summaries[0].counts.files, 1);
  assert.equal(summaries[1].counts.rowsWritten, 2);
  const text = lines.join("\n");
  ["gamma", "Gamma", "a".repeat(64), "file-a", "SAMPLE"].forEach((secret) => assert.equal(text.includes(secret), false, secret));
});

test("Analyze planning fetches ledger table metadata once, however many files it inspects", () => {
  const { BT } = approvalInstallation();
  const metadata = BT.Tables.metadata;
  let calls = 0;
  BT.Tables.metadata = (spreadsheet) => { calls += 1; return metadata(spreadsheet); };
  const count = (files) => {
    BT.DriveInbox.list = () => files;
    calls = 0;
    const plan = BT.ImportController.plan();
    assert.ok(plan.files.every((file) => file.status === "READY"), JSON.stringify(plan.files.map((file) => file.reason)));
    return calls;
  };
  const beta = { id: "file-d", name: "beta.csv", safeName: "beta.csv", hash: "d".repeat(64), text: fixtureText("beta.csv"), file: {} };
  const later = { ...gammaFile(), id: "file-c", hash: "c".repeat(64), text: fixtureText("gamma - release overlap test.csv") };
  const one = count([gammaFile()]);
  assert.equal(count([gammaFile(), later, beta]), one, "inspections share one snapshot");
});

test("Analyze planning inspects each ledger and source-format pair once", () => {
  const { BT } = approvalInstallation();
  const inspect = BT.LedgerWriter.inspect;
  const inspected = [];
  BT.LedgerWriter.inspect = (spreadsheet, adapter, options) => { inspected.push(`${adapter.destinationTab}/${adapter.sourceFormatId}`); return inspect(spreadsheet, adapter, options); };
  const beta = { id: "file-d", name: "beta.csv", safeName: "beta.csv", hash: "d".repeat(64), text: fixtureText("beta.csv"), file: {} };
  const later = { ...gammaFile(), id: "file-c", hash: "c".repeat(64), text: fixtureText("gamma - release overlap test.csv") };
  const wallet4 = { id: "file-e", name: "wallet-transactions.csv", safeName: "wallet-transactions.csv", hash: "e".repeat(64), text: fixtureText("wallet-transactions.csv"), file: {} };
  const wallet15 = { id: "file-f", name: "wallet-legacy.csv", safeName: "wallet-legacy.csv", hash: "f".repeat(64), text: fixtureText("wallet-legacy.csv"), file: {} };
  BT.DriveInbox.list = () => [gammaFile(), later, beta, wallet4, wallet15];
  const plan = BT.ImportController.plan();
  assert.deepEqual(plain(plan.files.map((file) => file.status)), ["READY", "READY", "READY", "READY", "READY"],
    "the four-column Wallet file writes its description into the existing Name column; no Description column is required");
  assert.deepEqual(inspected, ["Gamma Depot/gamma_depot", "Beta Skyline/beta_skyline", "Wallet CC/wallet_4", "Wallet CC/wallet_15"],
    "formats sharing a ledger are each inspected against their own columns");
  assert.equal(plan.files[0].inspection, plan.files[1].inspection, "the second Gamma file reuses the first inspection");
});

test("Analyze planning reconstructs historical identity once per ledger and keeps Inbox-order classification", () => {
  const { BT } = approvalInstallation();
  const existingIdentity = BT.LedgerWriter.existingIdentity;
  const reconstructed = [];
  BT.LedgerWriter.existingIdentity = (inspection) => { reconstructed.push(inspection.sheet.getName()); return existingIdentity(inspection); };
  const beta = { id: "file-d", name: "beta.csv", safeName: "beta.csv", hash: "d".repeat(64), text: fixtureText("beta.csv"), file: {} };
  const overlap = { ...gammaFile(), id: "file-c", hash: "c".repeat(64), text: fixtureText("gamma - release overlap test.csv") };
  const copy = { ...gammaFile(), id: "file-z" };
  BT.DriveInbox.list = () => [gammaFile(), copy, overlap, beta];
  const plan = BT.ImportController.plan();
  assert.deepEqual(reconstructed, ["Gamma Depot", "Beta Skyline"]);
  assert.deepEqual(plain(plan.files.map((file) => [file.source.id, file.status, file.reason, file.newRecords.length, file.duplicateCount, (file.keptOverlaps || []).length])), [
    ["file-a", "READY", "", 2, 0, 0],
    ["file-z", "READY", "SAME_INBOX_CONTENT_DUPLICATE", 0, 2, 0],
    // The overlap file's Pending row is a second weak occurrence of the store purchase, and the
    // first file planned only one.
    ["file-c", "READY", "", 1, 1, 0],
    ["file-d", "READY", "", 2, 0, 0]
  ], "the overlap file sees the first file's planned rows");
});

test("a malformed unrelated ledger does not block Analyze or Import of another ledger", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  const beta = ledgers.find(({ entry }) => entry.name === "Beta Skyline").sheet;
  beta.values[0] = beta.values[0].map(() => "");
  const betaBefore = JSON.stringify(beta.values);
  const betaFile = { id: "file-d", name: "beta.csv", safeName: "beta.csv", hash: "d".repeat(64), text: fixtureText("beta.csv"), file: { name: "beta.csv" } };
  BT.DriveInbox.list = () => [gammaFile()];
  const alone = BT.ImportController.analyze();
  assert.equal(alone.ready, 1, "a file for a healthy ledger analyzes although another ledger is malformed");

  BT.DriveInbox.list = () => [gammaFile(), betaFile];
  const gamma = spreadsheet.getSheetByName("Gamma Depot");
  const before = gamma.getLastRow();
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.ready, 1);
  assert.equal(analysis.rejected, 1, "the file targeting the malformed ledger fails safely");
  const imported = BT.ImportController.importApproved(true);
  const byName = Object.fromEntries(imported.results.map((result) => [result.fileName, result]));
  assert.equal(byName["gamma.csv"].status, "SUCCESS");
  assert.equal(byName["beta.csv"].status, "REJECTED");
  assert.equal(byName["beta.csv"].reason, "UNRECOGNIZED_LEDGER_SCHEMA");
  assert.equal(gamma.getLastRow(), before + 2);
  assert.equal(JSON.stringify(beta.values), betaBefore, "the malformed ledger is untouched");
});

test("Analyze reports historical rows it cannot score for identity without blocking the file", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  const gamma = gammaLedger(spreadsheet, ledgers);
  const description = gamma.sheet.values[0].indexOf("Description");
  gamma.sheet.values[1][description] = "SAMPLE UNSCORABLE";
  const classify = BT.Identity.classify;
  BT.Identity.classify = (adapter, fields) => {
    if (fields.description === "SAMPLE UNSCORABLE") throw new Error("IDENTITY_UNSCORABLE: SAMPLE UNSCORABLE");
    return classify(adapter, fields);
  };
  BT.DriveInbox.list = () => [gammaFile()];
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.ready, 1, "the file still analyzes");
  assert.equal(analysis.unscoredHistoricalRows, 1);
  const tracker = spreadsheet.getSheetByName(BT.Config.statusSheet);
  const warning = tracker.values.find((row) => row[0] === "Gamma Depot" && row[1] === "WARNING");
  assert.ok(warning, "a warning row names the ledger");
  assert.match(warning[2], /^1 existing row: .*Codes: IDENTITY_UNSCORABLE$/);
  assert.equal(warning[3], "Gamma Depot row 2");
  assert.equal(JSON.stringify(warning).includes("SAMPLE UNSCORABLE"), false, "no value is reported");
  assert.equal(tracker.values[1][2], "PASS", "a warning does not fail the analysis");
});

test("Analyze records every file's review cases with one review-table upsert", () => {
  const { BT, spreadsheet } = approvalInstallation();
  const upsert = BT.Review.upsert;
  const batches = [];
  BT.Review.upsert = (entries, backup) => { batches.push(entries.length); return upsert(entries, backup); };
  const second = { ...ambiguousFile(), id: "file-c", hash: "c".repeat(64), name: "other.csv", safeName: "other.csv", text: `${fixtureText("shade-sample.csv")}
` };
  BT.DriveInbox.list = () => [gammaFile(), ambiguousFile(), second];
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.rejected, 2);
  assert.deepEqual(batches, [2], "both rejected files' cases in one pass");
  const review = BT.Tables.values(spreadsheet, "review");
  const tracker = spreadsheet.getSheetByName(BT.Config.statusSheet);
  const cases = ["export.csv", "other.csv"].map((name) => tracker.values.find((row) => String(row[0]).startsWith(name))[4]);
  assert.equal(new Set(cases).size, 2, "each file reports its own case key");
  cases.forEach((key) => assert.ok(review.some((row) => row[0] === key), "the reported case is in the review table"));
  BT.Review.upsert = upsert;
  BT.ImportController.analyze();
  assert.equal(BT.Tables.values(spreadsheet, "review").length, review.length, "a rerun refreshes the same cases");
});

test("Analyze resolves the installation spreadsheet and validates Config once", () => {
  const { BT } = approvalInstallation();
  const counted = { spreadsheet: 0, config: 0 };
  const requireInstallation = BT.Util.requireInstallationSpreadsheet;
  const routing = BT.Setup.routingConfiguration;
  BT.Util.requireInstallationSpreadsheet = (...args) => { counted.spreadsheet += 1; return requireInstallation(...args); };
  BT.Setup.routingConfiguration = (...args) => { counted.config += 1; return routing(...args); };
  BT.DriveInbox.list = () => [gammaFile(), ambiguousFile()];
  const analysis = BT.ImportController.analyze();
  assert.equal(analysis.rejected, 1, "a review case is recorded too");
  assert.deepEqual(counted, { spreadsheet: 1, config: 1 });
});

test("Analyze stores a compact approved plan with no CSV or ledger content", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  BT.DriveInbox.list = () => [gammaFile(), ambiguousFile()];
  BT.ImportController.analyze();
  const manifest = BT.ImportApproval.load();
  const gamma = gammaLedger(spreadsheet, ledgers);
  const region = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId);
  assert.deepEqual(plain(manifest.targets["Gamma Depot"]), {
    destinationTab: "Gamma Depot", stableLedgerKey: gamma.account.stableLedgerKey, accountId: gamma.account.accountId,
    sheetId: gamma.sheet.getSheetId(), headerRow: 1, headers: plain(region.headers), tableId: gamma.table.tableId,
    lastDataRow: region.lastDataRow, tableLastRow: region.tableLastRow, dataThrough: BT.LedgerWriter.dataThrough({ headers: region.headers, region }, BT.SourceRegistry.bySourceFormatId("gamma_depot")) });
  const [ready, rejected] = manifest.files;
  assert.deepEqual(plain({ ...ready, recordIdsDigest: undefined }), { fileId: "file-a", hash: "a".repeat(64), safeName: "gamma.csv", status: "READY", reason: "",
    affectedRows: "", accountId: "gamma_depot", sourceFormatId: "gamma_depot", target: "Gamma Depot", dataThrough: "2026-05-02",
    duplicateCount: 0, rows: [2, 3], adjustedRows: [], keptOverlaps: [] });
  assert.match(ready.recordIdsDigest, /^[0-9a-f]{64}$/);
  assert.deepEqual(plain({ ...rejected, reviewCase: undefined }), { fileId: "file-b", hash: "b".repeat(64), safeName: "export.csv", status: "REJECTED", reason: "AMBIGUOUS_SOURCE", affectedRows: "Source-level" });
  assert.match(rejected.reviewCase, /^[0-9a-f]{64}$/, "the review case Analyze recorded");
  const text = JSON.stringify(manifest);
  ["SAMPLE STORE", "SAMPLE PAYMENT", "SAMPLE MEMBER", "86.97"].forEach((value) => assert.equal(text.includes(value), false, value));
  BT.ImportController.importApproved(true);
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_MISSING/, "Import consumes the approval");
});

test("an approved source is current only while its bytes hash the same", () => {
  const { BT } = approvalInstallation();
  const files = [gammaFile()];
  BT.DriveInbox.list = () => files;
  BT.ImportController.analyze();
  const [entry] = BT.ImportApproval.load().files;
  assert.equal(BT.ImportApproval.verifySource(entry).id, "file-a");
  files[0] = { ...gammaFile(), name: "renamed.csv", safeName: "renamed.csv" };
  assert.ok(BT.ImportApproval.verifySource(entry), "a rename alone is not a change");
  files[0] = { ...gammaFile(), hash: "e".repeat(64) };
  assert.equal(BT.ImportApproval.verifySource(entry), null, "changed bytes");
  files.length = 0;
  assert.equal(BT.ImportApproval.verifySource(entry), null, "a file that can no longer be read");
});

test("an analyzed ledger is stale when its structure or data edge changes", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  BT.DriveInbox.list = () => [gammaFile()];
  BT.ImportController.analyze();
  const target = BT.ImportApproval.load().targets["Gamma Depot"];
  const gamma = gammaLedger(spreadsheet, ledgers);
  const check = () => BT.ImportApproval.verifyTarget(spreadsheet, BT.Tables.metadata(spreadsheet), target);
  const restore = JSON.stringify(gamma.sheet.values);
  const reset = () => { gamma.sheet.values = JSON.parse(restore); };
  const getRange = gamma.sheet.getRange.bind(gamma.sheet);
  const reads = [];
  gamma.sheet.getRange = (row, column, rows, columns) => { reads.push(rows); return getRange(row, column, rows, columns); };
  assert.equal(check().stale, false);
  assert.ok(reads.length <= 2 && reads.every((rows) => rows <= 2), `only the header and edge rows are read: ${reads}`);
  gamma.sheet.getRange = getRange;
  assert.equal(check().table.tableId, gamma.table.tableId);

  gamma.sheet.getRange(target.lastDataRow + 1, 1, 1, 1).setValues([["Cleared"]]);
  assert.equal(check().reason, "TARGET_DATA_CHANGED", "a row appended after analysis");
  reset();
  gamma.sheet.getRange(target.lastDataRow, 1, 1, target.headers.length).setValues([Array(target.headers.length).fill("")]);
  assert.equal(check().reason, "TARGET_DATA_CHANGED", "the last analyzed row removed");
  reset();
  gamma.sheet.getRange(target.headerRow, 2, 1, 1).setValues([["Renamed"]]);
  assert.equal(check().reason, "TARGET_HEADERS_CHANGED");
  reset();
  gamma.sheet.setName("Gamma Renamed");
  assert.equal(check().reason, "TARGET_SHEET_CHANGED");
  gamma.sheet.setName("Gamma Depot");
  const tableId = gamma.table.tableId;
  gamma.table.tableId = "replacement";
  assert.equal(check().reason, "TARGET_TABLE_CHANGED");
  gamma.table.tableId = tableId;
  gamma.sheet.getRange(target.lastDataRow - 1, 3, 1, 1).setValues([["SAMPLE EDITED INSIDE"]]);
  assert.equal(check().stale, false, "an edit inside the historical body is deliberately not detected");
});

test("an empty analyzed ledger is stale once its first body row is filled", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  const gamma = gammaLedger(spreadsheet, ledgers);
  const width = gamma.table.range.endColumnIndex;
  gamma.sheet.values = [gamma.sheet.values[0]];
  BT.DriveInbox.list = () => [gammaFile()];
  BT.ImportController.analyze();
  const target = BT.ImportApproval.load().targets["Gamma Depot"];
  assert.equal(target.lastDataRow, target.headerRow);
  const check = () => BT.ImportApproval.verifyTarget(spreadsheet, BT.Tables.metadata(spreadsheet), target);
  assert.equal(check().stale, false);
  gamma.sheet.getRange(target.headerRow + 1, width, 1, 1).setValues([["SAMPLE"]]);
  assert.equal(check().reason, "TARGET_DATA_CHANGED");
});

test("Import restores collision-adjusted Record IDs and records kept overlaps from the stored plan", () => {
  const { BT, spreadsheet } = approvalInstallation();
  const original = { id: "file-a", name: "delta_cc.csv", safeName: "delta_cc.csv", hash: "a".repeat(64), text: fixtureText("delta_cc.csv"), file: { name: "delta_cc.csv" } };
  BT.DriveInbox.list = () => [original];
  BT.ImportController.analyze();
  assert.equal(BT.ImportController.importApproved(true).results[0].status, "SUCCESS");
  // Same memo token (so the same Record ID) with a different amount: a kept overlap whose ID collides.
  const changed = { ...original, id: "file-c", hash: "c".repeat(64), text: original.text.replace("-12.34", "-13.34"), file: { name: "delta_cc.csv" } };
  BT.DriveInbox.list = () => [changed];
  const plan = BT.ImportController.plan();
  const kept = plan.files[0].keptOverlaps[0];
  assert.ok(kept, "the Pending row is a kept overlap of the imported Cleared row");
  const approvedId = kept.row.recordId;
  BT.ImportController.analyze();
  const [entry] = BT.ImportApproval.load().files;
  assert.deepEqual(plain(entry.adjustedRows), [kept.row.sourceRow], "its Record ID was adjusted for the collision");
  const imported = BT.ImportController.importApproved(true);
  assert.equal(imported.results[0].status, "SUCCESS", JSON.stringify(imported.results[0]));
  assert.equal(imported.results[0].keptOverlapCount, 1);
  const deltaCc = spreadsheet.getSheetByName("Delta CC");
  const region = BT.Tables.ledgerRegion(spreadsheet, deltaCc, 1, BT.SourceRegistry.bySourceFormatId("delta_cc").accountId);
  const amount = region.headers.indexOf("Amount");
  assert.equal(region.body[region.lastDataRow - 2][amount], -13.34, "the changed row was written");
  const recordColumn = region.headers.indexOf("Record ID");
  if (recordColumn !== -1) assert.equal(region.body[region.lastDataRow - 2][recordColumn], approvedId, "the written row carries the approved, adjusted ID");
  const duplicates = BT.Tables.values(spreadsheet, "duplicates");
  assert.equal(duplicates.length, 2, "one kept-overlap row in the duplicate table");
  assert.deepEqual(JSON.parse(duplicates[1][6]), plain(entry.keptOverlaps[0].differences));
});

test("Import writes exactly the approved rows when ambiguity spans files, and only kept overlaps reach the duplicate table", () => {
  const { BT, spreadsheet } = approvalInstallation();
  const csv = (...rows) => ["Date,Transaction,Name,Memo,Amount", ...rows].join("\n");
  const file = (id, text) => ({ id, name: `${id}-delta_cc.csv`, safeName: `${id}-delta_cc.csv`, hash: id.repeat(64).slice(0, 64), text, file: { name: `${id}-delta_cc.csv` } });
  const purchase = "01/05/2026,DEBIT,SAMPLE PURCHASE,11111111111111111111111; 05411; ; ; ;,-10.00";
  const other = "01/06/2026,DEBIT,SAMPLE OTHER,22222222222222222222222; 05411; ; ; ;,-5.00";
  BT.DriveInbox.list = () => [file("a", csv(purchase, other))];
  BT.ImportController.analyze();
  assert.equal(BT.ImportController.importApproved(true).results[0].status, "SUCCESS");
  const deltaCc = spreadsheet.getSheetByName("Delta CC");
  const accountId = BT.SourceRegistry.bySourceFormatId("delta_cc").accountId;
  const lastDataRow = () => BT.Tables.ledgerRegion(spreadsheet, deltaCc, 1, accountId).lastDataRow;
  const before = lastDataRow();
  // An empty native table spans one blank body row, so recorded rows are the nonblank ones.
  const keptRows = () => BT.Tables.values(spreadsheet, "duplicates").slice(1).filter((row) => row.some((value) => value !== "")).length;
  const duplicatesBefore = keptRows();

  const updated = file("b", csv(purchase.replace("SAMPLE PURCHASE", "SAMPLE PURCHASE UPDATED")));
  const fee = file("c", csv("01/05/2026,DEBIT,SAMPLE FEE,11111111111111111111111; 05411; ; ; ;,-2.00", other));
  BT.DriveInbox.list = () => [updated, fee, gammaFile()];
  const analysis = BT.ImportController.analyze();
  assert.deepEqual([analysis.newRows, analysis.duplicateRows, analysis.keptOverlapRows], [2, 3, 1],
    "the changed purchase is a kept overlap and the fee sharing its token is new; the other ledger already holds its two rows");
  const existingIdentity = BT.LedgerWriter.existingIdentity;
  const reconcile = BT.Identity.reconcile;
  BT.LedgerWriter.existingIdentity = () => assert.fail("Import must not reconstruct historical identity");
  BT.Identity.reconcile = () => assert.fail("Import must not reconcile");
  const imported = BT.ImportController.importApproved(true);
  BT.LedgerWriter.existingIdentity = existingIdentity;
  BT.Identity.reconcile = reconcile;
  assert.deepEqual(plain(imported.results.map((result) => [result.status, result.newCount, result.keptOverlapCount])),
    [["SUCCESS", 1, 1], ["SUCCESS", 1, 0], ["SUCCESS", 0, 0]]);
  assert.equal(lastDataRow(), before + 2, "exactly the two approved Delta CC rows were written");
  assert.equal(keptRows(), duplicatesBefore + 1, "only the kept overlap reaches the duplicate table");

  BT.DriveInbox.list = () => [{ ...updated, id: "reupload-b" }, { ...fee, id: "reupload-c" }];
  const repeat = BT.ImportController.analyze();
  assert.deepEqual([repeat.newRows, repeat.keptOverlapRows], [0, 0], "byte-identical reuploads plan nothing");
  BT.ImportController.importApproved(true);
  assert.equal(lastDataRow(), before + 2);
  assert.equal(keptRows(), duplicatesBefore + 1);
});

test("a Config change that reroutes an approved format since analysis leaves the file in the Inbox", () => {
  const { BT, spreadsheet, moved } = approvalInstallation();
  BT.DriveInbox.list = () => [gammaFile()];
  BT.ImportController.analyze();
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  const row = config.values.findIndex((values) => values[0] === "gamma_depot");
  config.getRange(row + 1, 4, 1, 1).setValues([[false]]);
  const imported = BT.ImportController.importApproved(true);
  assert.equal(imported.results[0].status, "BLOCKED");
  assert.equal(imported.results[0].reason, "IMPORT_APPROVAL_STALE_FILE");
  assert.deepEqual(moved.processed, []);
});

test("an older export after analysis keeps the ledger's analyzed Data Through", () => {
  const { BT, spreadsheet, ledgers } = approvalInstallation();
  const gamma = gammaLedger(spreadsheet, ledgers);
  const region = BT.Tables.ledgerRegion(spreadsheet, gamma.sheet, 1, gamma.account.accountId);
  gamma.sheet.getRange(region.lastDataRow, region.headers.indexOf("Date") + 1, 1, 1).setValues([["06/30/2026"]]);
  BT.DriveInbox.list = () => [gammaFile()];
  BT.ImportController.analyze();
  assert.equal(BT.ImportApproval.load().targets["Gamma Depot"].dataThrough, "2026-06-30");
  const imported = BT.ImportController.importApproved(true);
  assert.equal(imported.results[0].dataThrough, "2026-06-30", "the May export does not lower it");
  assert.equal(BT.Util.getScriptProperties().getProperty(BT.Config.dataThroughPrefix + gamma.account.stableLedgerKey), "2026-06-30");
});

test("Import without a prior analysis is a missing approval: no backup", () => {
  const { context, BT } = approvalInstallation();
  BT.DriveInbox.list = () => [gammaFile()];
  const backups = context.backups;
  assert.throws(() => BT.ImportController.importApproved(true), /IMPORT_APPROVAL_MISSING/);
  assert.equal(context.backups, backups);
});

test("a failed analysis leaves no approval behind", () => {
  const { BT, approval } = approvalInstallation();
  BT.DriveInbox.list = () => [gammaFile()];
  BT.ImportController.analyze();
  assert.ok(approval(), "a completed analysis stores its approval");
  BT.Reporting.show = () => { throw new Error("REPORT_FAILED"); };
  assert.throws(() => BT.ImportController.analyze(), /REPORT_FAILED/);
  assert.equal(approval(), null);
});

// --- Ledger sheet names: exact first, then one normalized-equivalent name ---

const blockedAlpha = "LEDGER_BLOCKED: Alpha (NATIVE_TABLE_REQUIRED)";

function configAccounts(BT, spreadsheet) {
  return BT.Setup.validateConfig(spreadsheet.getSheetByName(BT.Config.configSheet)).accounts;
}

function setConfigAccount(BT, spreadsheet, accountId, destinationTab, enabled) {
  const config = spreadsheet.getSheetByName(BT.Config.configSheet);
  const row = config.values.findIndex((values) => values[0] === accountId);
  assert.ok(row > 2, `${accountId} has a Config row`);
  config.getRange(row + 1, 3, 1, 2).setValues([[destinationTab, enabled]]);
}

test("normalized sheet names compare case-insensitively without spaces, underscores, or hyphens", () => {
  const { BT } = installation({ ledgers: false });
  const key = BT.Setup.normalizeSheetName("NorthBank Checking");
  ["North Bank Checking", "north_bank-checking", "NORTH-BANK-CHECKING", "NorthBank  Checking"].forEach((name) => assert.equal(BT.Setup.normalizeSheetName(name), key, name));
  assert.notEqual(BT.Setup.normalizeSheetName("Delta"), BT.Setup.normalizeSheetName("Delta CC"));
  assert.notEqual(BT.Setup.normalizeSheetName("NorthBank Checking"), BT.Setup.normalizeSheetName("NorthBank Grocer"));
});

test("first-install discovery adopts separator and capitalization variants under their actual sheet names", () => {
  const { context, BT, spreadsheet, ledgers } = installation({ production: true });
  const renamed = { "NorthBank Checking": "North Bank Checking", "Northbank Coin+": "North bank Coin+", "NorthBank Grocer": "north_bank-grocer", "NorthBank Shade CC": "NORTH-BANK-SHADE-CC" };
  ledgers.forEach(({ sheet }) => { if (renamed[sheet.getName()]) sheet.setName(renamed[sheet.getName()]); });
  const sheetCount = spreadsheet.getSheets().length;
  const ledgerBefore = JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, ledgerTable(spreadsheet, sheet)]));
  const result = BT.ProductionSetup.apply();
  assert.equal(result.blocked, 1, "only Alpha");
  assert.equal(spreadsheet.getSheets().length, sheetCount + 3, "only the three project sheets are created; no replacement ledgers");
  assert.equal(JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, ledgerTable(spreadsheet, sheet)])), ledgerBefore);
  const accounts = configAccounts(BT, spreadsheet);
  assert.deepEqual(["northbank_checking", "northbank_coin_plus", "northbank_grocer", "northbank_shade"].map((id) => [accounts[id].destinationTab, accounts[id].enabled]),
    [["North Bank Checking", true], ["North bank Coin+", true], ["north_bank-grocer", true], ["NORTH-BANK-SHADE-CC", true]]);
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [blockedAlpha]);
  assert.equal(BT.ProductionSetup.apply().actions, 0, "the second Setup is a no-op");
  assert.equal(context.backups, 1);
});

test("an exact sheet name wins over a normalized-equivalent one", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  const exact = ledgers.find(({ entry }) => entry.name === "NorthBank Checking").sheet;
  spreadsheet.insertSheet("North Bank Checking").values = exact.values.map((row) => row.slice());
  assert.equal(BT.Setup.resolveLedgerSheet(spreadsheet, "NorthBank Checking").sheet, exact);
  assert.equal(BT.Setup.resolveLedgerSheet(spreadsheet, "NorthBank Checking").match, "EXACT");
  BT.ProductionSetup.apply();
  const account = configAccounts(BT, spreadsheet).northbank_checking;
  assert.deepEqual([account.destinationTab, account.enabled], ["NorthBank Checking", true]);
});

test("two normalized-equivalent sheets fail closed: the ledger is not adopted and no sheet is created", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  const checking = ledgers.find(({ entry }) => entry.name === "NorthBank Checking").sheet;
  checking.setName("North Bank Checking");
  spreadsheet.insertSheet("north_bank_checking").values = checking.values.map((row) => row.slice());
  assert.equal(BT.Setup.resolveLedgerSheet(spreadsheet, "NorthBank Checking").issue, "AMBIGUOUS_LEDGER_SHEET");
  const preview = BT.ProductionSetup.preview();
  assert.ok(preview.summary.includes("LEDGER_NOT_ADOPTED: NorthBank Checking (AMBIGUOUS_LEDGER_SHEET)"), preview.summary.join("\n"));
  BT.ProductionSetup.apply();
  assert.equal(configAccounts(BT, spreadsheet).northbank_checking.enabled, false);
  assert.equal(spreadsheet.getSheetByName("NorthBank Checking"), null);
});

test("a normalized-equivalent sheet without a supported ledger schema is not adopted", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  const checking = ledgers.find(({ entry }) => entry.name === "NorthBank Checking").sheet;
  checking.setName("North Bank Checking");
  checking.values = [["Unrelated", "Columns"], ["SAMPLE", 1]];
  BT.ProductionSetup.apply();
  const account = configAccounts(BT, spreadsheet).northbank_checking;
  assert.deepEqual([account.destinationTab, account.enabled], ["NorthBank Checking", false]);
  assert.equal(spreadsheet.getSheetByName("NorthBank Checking"), null);
  assert.deepEqual(checking.values, [["Unrelated", "Columns"], ["SAMPLE", 1]]);
});

test("a disabled Config row is never renamed, adopted, or enabled by Setup", () => {
  const cases = [
    // [Config destination, workbook sheet name]; every row keeps its destination and stays disabled
    ["NorthBank Checking", "North Bank Checking"],
    ["NorthBank Checking", "north_bank-checking"],
    ["North Bank Checking", "NorthBank Checking"],
    ["NorthBank Checking", "NorthBank Checking"],
    ["My Checking", "my-checking"]
  ];
  cases.forEach(([configured, sheetName]) => {
    const { context, BT, spreadsheet, ledgers } = installation({ production: true });
    BT.ProductionSetup.apply();
    ledgers.find(({ entry }) => entry.name === "NorthBank Checking").sheet.setName(sheetName);
    setConfigAccount(BT, spreadsheet, "northbank_checking", configured, false);
    const sheetCount = spreadsheet.getSheets().length;
    BT.ProductionSetup.apply();
    const account = configAccounts(BT, spreadsheet).northbank_checking;
    assert.deepEqual([account.destinationTab, account.enabled], [configured, false], `${configured} / ${sheetName}`);
    assert.equal(spreadsheet.getSheets().length, sheetCount, "no sheet is created");
    const backups = context.backups;
    assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [blockedAlpha], `${configured} / ${sheetName} rerun`);
    assert.equal(BT.ProductionSetup.apply().actions, 0);
    assert.equal(context.backups, backups);
  });
});

test("a disabled Config row is left untouched beside a sheet another enabled account already uses", () => {
  const { BT, spreadsheet } = installation({ production: true });
  BT.ProductionSetup.apply();
  setConfigAccount(BT, spreadsheet, "northbank_grocer", "NorthBank Checking", true);
  setConfigAccount(BT, spreadsheet, "northbank_checking", "North Bank Checking", false);
  const preview = BT.ProductionSetup.preview();
  assert.ok(!preview.summary.some((line) => line.includes("LEDGER_NOT_ADOPTED")), preview.summary.join("\n"));
  BT.ProductionSetup.apply();
  const accounts = configAccounts(BT, spreadsheet);
  assert.deepEqual([accounts.northbank_checking.destinationTab, accounts.northbank_checking.enabled], ["North Bank Checking", false]);
  assert.deepEqual([accounts.northbank_grocer.destinationTab, accounts.northbank_grocer.enabled], ["NorthBank Checking", true]);
});

test("an enabled Config row follows a renamed sheet; an ambiguous one is rejected instead of recreated", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  BT.ProductionSetup.apply();
  const checking = ledgers.find(({ entry }) => entry.name === "NorthBank Checking").sheet;
  checking.setName("North Bank Checking");
  const sheetCount = spreadsheet.getSheets().length;
  BT.ProductionSetup.apply();
  assert.equal(configAccounts(BT, spreadsheet).northbank_checking.destinationTab, "North Bank Checking");
  assert.equal(spreadsheet.getSheets().length, sheetCount);
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [blockedAlpha]);

  const grocer = ledgers.find(({ entry }) => entry.name === "NorthBank Grocer").sheet;
  grocer.setName("North Bank Grocer");
  spreadsheet.insertSheet("north-bank-grocer").values = grocer.values.map((row) => row.slice());
  const result = BT.ProductionSetup.apply();
  assert.equal(result.rejected, 2, "Alpha blocked and Grocer rejected");
  assert.equal(spreadsheet.getSheetByName("NorthBank Grocer"), null, "no replacement ledger is created");
  const accounts = configAccounts(BT, spreadsheet);
  assert.deepEqual([accounts.northbank_grocer.destinationTab, accounts.northbank_grocer.enabled], ["NorthBank Grocer", true], "the enabled row is left as it was");
  const status = spreadsheet.getSheetByName(BT.Config.statusSheet);
  assert.ok(status.values.some((row) => row[0] === "NorthBank Grocer" && row[1] === "REJECTED" && row[2] === "AMBIGUOUS_LEDGER_SHEET"));
});

test("ledger tables are adopted whatever their names: spaces, capitalization, and old freshness text", () => {
  const { BT, spreadsheet, ledgers } = installation({ production: true });
  const names = ["my ledger", "BETA Skyline up to 20250101", "Table 7", "depot_cc", "delta (old)", "Delta CC up to 20240505"];
  spreadsheet.nativeTables.forEach((table, index) => { table.name = names[index % names.length] + (index >= names.length ? ` ${index}` : ""); });
  const before = JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, ledgerTable(spreadsheet, sheet)]));
  const result = BT.ProductionSetup.apply();
  assert.equal(result.blocked, 1, "only Alpha, which has no table");
  assert.equal(JSON.stringify(ledgers.map(({ sheet }) => [sheet.values, ledgerTable(spreadsheet, sheet)])), before, "every table kept its name and range");
  assert.deepEqual(Array.from(BT.ProductionSetup.preview().summary), [blockedAlpha]);
});

// --- Privacy Check outside the enabled ledgers ---

function privacyWorkbook() {
  const installed = installation({ production: true });
  const { BT, spreadsheet, ledgers } = installed;
  BT.ProductionSetup.apply();
  const positions = spreadsheet.getSheetByName("Delta Positions");
  positions.values = [
    ["Positions as of SAMPLE", "", "", ""],
    ["Account Number", "Symbol", "Receipt ID", "Acct #"],
    ["Z12345678", "SAMPLE A", "123456789", ""],
    ["Z87654321", "SAMPLE B", "123456780", "Z11112222"],
    ["Account Total", "", "", ""]
  ];
  positions.formulas = [[], [], [], ["", "", "", "=\"Z11112222\""]];
  const delta = ledgers.find(({ entry }) => entry.name === "Delta").sheet;
  const account = delta.values[0].indexOf("Account Number");
  delta.values[1][account] = "Z26-7111111-1";
  const statusRows = () => spreadsheet.getSheetByName(BT.Config.statusSheet).values;
  return { ...installed, positions, delta, account, statusRows };
}

const positionsLine = "Delta Positions — Account Number (A): first A3 → 5678; 2 cells";
const positionsFormulaLine = "Delta Positions — Acct # (D): 1 cell produced by formulas — correct manually";

test("Privacy Check finds exposures on non-ledger sheets and, when declined, leaves them untouched and pending", () => {
  const { context, BT, positions, delta, account, statusRows } = privacyWorkbook();
  const before = JSON.stringify([positions.values, positions.formulas]);
  const backups = context.backups;
  let asked = null;
  const result = BT.Sanitizer.privacyCheck({ confirm: (lines) => { asked = Array.from(lines); return false; } });
  assert.deepEqual(asked, [positionsLine], "one line per sheet column, formula cells are not offered");
  assert.ok(!asked.join("\n").includes("12345678"), "no original account number is echoed");
  assert.equal(JSON.stringify([positions.values, positions.formulas]), before, "declined cells are unchanged");
  assert.equal(delta.values[1][account], "11-1", "the enabled ledger is still repaired");
  assert.equal(context.backups, backups + 1);
  assert.equal(result.repairedCells, 1);
  assert.equal(result.externalRepaired, 0);
  assert.equal(result.pending, 2);
  assert.equal(result.status, "PARTIAL");
  assert.ok(statusRows().some((row) => row[1] === "PENDING" && row[2] === positionsLine && row[3] === "Delta Positions"));
  assert.ok(statusRows().some((row) => row[1] === "WARNING" && row[2] === positionsFormulaLine));

  // A caller without a confirmation (no UI) declines the same way, and a clean ledger needs no backup.
  const again = BT.Sanitizer.privacyCheck();
  assert.equal(again.pending, 2);
  assert.equal(context.backups, backups + 1);
  assert.equal(JSON.stringify([positions.values, positions.formulas]), before);
});

test("an approved Privacy Check changes only the listed non-ledger cells after one backup", () => {
  const { context, BT, spreadsheet, positions, delta, account, statusRows } = privacyWorkbook();
  const others = () => JSON.stringify(spreadsheet.getSheets().filter((sheet) => sheet !== positions && sheet !== delta &&
    !sheet.getName().startsWith("_Budget Tracker")).map((sheet) => [sheet.values, sheet.formulas]));
  const othersBefore = others();
  const expected = JSON.parse(JSON.stringify(positions.values));
  expected[2][0] = "5678";
  expected[3][0] = "4321";
  const backups = context.backups;
  const result = BT.Sanitizer.privacyCheck({ confirm: () => true });
  assert.deepEqual(positions.values, expected, "only A3 and A4 changed; receipt IDs and the formula cell are untouched");
  assert.equal(positions.formulas[3][3], "=\"Z11112222\"");
  assert.equal(delta.values[1][account], "11-1");
  assert.equal(others(), othersBefore);
  assert.equal(context.backups, backups + 1, "one backup covers ledger and approved fixes");
  assert.equal(result.externalRepaired, 2);
  assert.equal(result.pending, 1, "the formula finding still needs manual correction");
  assert.ok(statusRows().some((row) => row[1] === "REPAIRED" && row[2] === positionsLine));

  let asked = false;
  const rerun = BT.Sanitizer.privacyCheck({ confirm: () => { asked = true; return true; } });
  assert.equal(asked, false, "nothing left to approve");
  assert.equal(rerun.externalRepaired, 0);
  assert.equal(context.backups, backups + 1, "a clean rerun makes no backup");
});

test("Privacy Check writes nothing when the workbook changes between approval and the locked scan", () => {
  const { context, BT, positions, delta, account } = privacyWorkbook();
  const backups = context.backups;
  const ledgerBefore = delta.values[1][account];
  assert.throws(() => BT.Sanitizer.privacyCheck({ confirm: () => {
    positions.values[4][0] = "Z99998888";
    return true;
  } }), /PRIVACY_PLAN_CHANGED/);
  assert.equal(context.backups, backups);
  assert.equal(positions.values[2][0], "Z12345678");
  assert.equal(delta.values[1][account], ledgerBefore);
});
