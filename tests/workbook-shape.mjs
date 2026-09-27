import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { Sheet, Spreadsheet } from "./sheet-mocks.mjs";

const fixturePath = path.join(path.dirname(fileURLToPath(import.meta.url)), "fixtures", "dev-workbook-shape.json");

export function loadWorkbookShape() {
  return JSON.parse(fs.readFileSync(fixturePath, "utf8"));
}

export function columnNumber(letters) {
  return [...letters].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0);
}

const clone = (value) => JSON.parse(JSON.stringify(value));

function overlaps(left, right) {
  return left.sheetId === right.sheetId &&
    left.startRowIndex < right.endRowIndex && right.startRowIndex < left.endRowIndex &&
    left.startColumnIndex < right.endColumnIndex && right.startColumnIndex < left.endColumnIndex;
}

// A fake Advanced Sheets service holding native tables on the mock spreadsheet. It enforces the
// constraints the live service enforces (unique names, no overlapping tables) and the least
// convenient observed behavior (a header-only table gains one blank body row; deleting a table
// clears its cells) so Setup cannot pass locally by relying on friendlier semantics.
export function fakeSheets(spreadsheet) {
  spreadsheet.nativeTables ||= [];
  const requests = [];
  let nextTableId = 1;
  const sheetFor = (sheetId) => spreadsheet.getSheets().find((sheet) => sheet.getSheetId() === sheetId);
  const validate = (table) => {
    if (!(table.range.endRowIndex > table.range.startRowIndex)) throw new Error("fake Sheets: empty table range");
    if (spreadsheet.nativeTables.some((other) => other.tableId !== table.tableId && other.name === table.name)) {
      throw new Error(`fake Sheets: duplicate table name ${table.name}`);
    }
    if (spreadsheet.nativeTables.some((other) => other.tableId !== table.tableId && overlaps(other.range, table.range))) {
      throw new Error(`fake Sheets: table ${table.name} overlaps another table`);
    }
  };
  const writeHeaders = (table) => {
    const sheet = sheetFor(table.range.sheetId);
    const names = (table.columnProperties || []).map((column) => column.columnName);
    if (names.length) sheet.getRange(table.range.startRowIndex + 1, table.range.startColumnIndex + 1, 1, names.length).setValues([names]);
  };
  const service = {
    requests,
    Spreadsheets: {
      get: () => ({
        sheets: spreadsheet.getSheets().map((sheet) => ({
          properties: { sheetId: sheet.getSheetId(), title: sheet.getName() },
          tables: clone(spreadsheet.nativeTables.filter((table) => table.range.sheetId === sheet.getSheetId()))
        }))
      }),
      batchUpdate: (body) => {
        const replies = body.requests.map((request) => {
          requests.push(request);
          if (request.addTable) {
            const table = clone(request.addTable.table);
            table.tableId = `table-${nextTableId++}`;
            if (table.range.endRowIndex - table.range.startRowIndex === 1) table.range.endRowIndex += 1;
            // Without explicit column properties Sheets names each column from its header cell.
            if (!table.columnProperties) {
              const width = table.range.endColumnIndex - table.range.startColumnIndex;
              const header = sheetFor(table.range.sheetId).getRange(table.range.startRowIndex + 1, table.range.startColumnIndex + 1, 1, width).getValues()[0];
              table.columnProperties = header.map((value, index) => ({ columnIndex: index, columnName: String(value).trim() || `Column ${index + 1}` }));
            }
            validate(table);
            spreadsheet.nativeTables.push(table);
            writeHeaders(table);
            return { addTable: { table: clone(table) } };
          } else if (request.updateTable) {
            const table = spreadsheet.nativeTables.find((entry) => entry.tableId === request.updateTable.table.tableId);
            if (!table) throw new Error("fake Sheets: unknown table");
            const updated = clone(table);
            request.updateTable.fields.split(",").forEach((field) => { updated[field] = clone(request.updateTable.table[field]); });
            validate(updated);
            Object.assign(table, updated);
            writeHeaders(table);
          } else if (request.deleteTable) {
            const table = spreadsheet.nativeTables.find((entry) => entry.tableId === request.deleteTable.tableId);
            if (!table) throw new Error("fake Sheets: unknown table");
            const range = table.range;
            sheetFor(range.sheetId).getRange(range.startRowIndex + 1, range.startColumnIndex + 1,
              range.endRowIndex - range.startRowIndex, range.endColumnIndex - range.startColumnIndex).clearContent();
            spreadsheet.nativeTables.splice(spreadsheet.nativeTables.indexOf(table), 1);
          } else if (request.updateCells) {
            const { range, rows } = request.updateCells;
            const sheet = sheetFor(range.sheetId);
            if (!sheet) throw new Error(`fake Sheets: unknown sheet ${range.sheetId}`);
            if (range.endColumnIndex > sheet.getMaxColumns() || range.endRowIndex > sheet.getMaxRows()) throw new Error("fake Sheets: range exceeds grid limits");
            const height = range.endRowIndex - range.startRowIndex;
            const width = range.endColumnIndex - range.startColumnIndex;
            const values = Array.from({ length: height }, (_, row) => Array.from({ length: width }, (_, column) => {
              const value = rows?.[row]?.values?.[column]?.userEnteredValue || {};
              return value.stringValue ?? value.numberValue ?? value.boolValue ?? "";
            }));
            sheet.getRange(range.startRowIndex + 1, range.startColumnIndex + 1, height, width).setValues(values);
            for (let row = range.startRowIndex; row < range.endRowIndex; row += 1) {
              for (let column = range.startColumnIndex; column < range.endColumnIndex; column += 1) {
                if (sheet.formulas[row]) sheet.formulas[row][column] = "";
              }
            }
          } else if (request.moveDimension) {
            const { source, destinationIndex } = request.moveDimension;
            const sheet = sheetFor(source.sheetId);
            [sheet.values, sheet.formulas].forEach((grid) => grid.forEach((row) => {
              const width = Math.max(row.length, destinationIndex, source.endIndex);
              while (row.length < width) row.push("");
              const moved = row.splice(source.startIndex, source.endIndex - source.startIndex);
              const target = destinationIndex > source.startIndex ? destinationIndex - moved.length : destinationIndex;
              row.splice(target, 0, ...moved);
            }));
          } else {
            throw new Error(`fake Sheets: unsupported request ${Object.keys(request)[0]}`);
          }
          return {};
        });
        return { replies };
      }
    }
  };
  return service;
}

function nativeTable(spreadsheet, sheet, name, startColumn, headerRow, headers, bodyRows) {
  spreadsheet.nativeTables ||= [];
  spreadsheet.nativeTables.push({
    tableId: `seed-${spreadsheet.nativeTables.length + 1}`, name,
    range: { sheetId: sheet.getSheetId(), startRowIndex: headerRow - 1, endRowIndex: headerRow + bodyRows,
      startColumnIndex: startColumn - 1, endColumnIndex: startColumn - 1 + headers.length },
    columnProperties: headers.map((header, index) => ({ columnIndex: index, columnName: header, columnType: "TEXT" }))
  });
}

function write(sheet, row, column, rows) {
  if (!rows.length) return;
  sheet.getRange(row, column, rows.length, rows[0].length).setValues(rows);
}

// Synthetic bodies for each DEV project table: code-derived for configuration, visibly fabricated
// ("SAMPLE") for history/review/log so preservation can be asserted without real data.
function syntheticBody(context, sheetName, table) {
  const BT = context.BT;
  if (sheetName === BT.Config.configSheet) {
    if (table.title === "[Accounts]") {
      return BT.SourceRegistry.allAccounts().map((account) => [account.accountId, account.destinationWorkbook, account.destinationTab, true]);
    }
    if (table.title === "[Source Formats]") {
      return BT.SourceRegistry.all().map((format) => [format.sourceFormatId, format.accountId, format.formatDescription, format.dataThroughField, format.identityStrategy, true]);
    }
    if (table.title === "[Detection Rules]") {
      return BT.SourceRegistry.defaultDetectionRules().map((rule) => [rule.sourceFormatId, rule.evidenceType, rule.evidenceValue, rule.enabled]);
    }
    return Array.from({ length: table.bodyRows }, (_, index) => [`SAMPLE guide ${index + 1}`, "SAMPLE purpose"]);
  }
  if (table.blankBody) return [];
  return Array.from({ length: table.bodyRows }, (_, index) => table.headers.map((header, column) => {
    if (header === "State") return index % 2 ? "RESOLVED" : "OPEN";
    return column === 0 ? `SAMPLE ${table.title} ${index + 1}` : `SAMPLE ${header}`;
  }));
}

export function buildProjectSheet(context, entry) {
  const sheet = new Sheet(entry.name, [[]]);
  if (entry.reportArea) {
    write(sheet, 1, 1, [[entry.reportArea.firstCell, "Purpose", "SAMPLE report", "", "", ""]]);
    write(sheet, 2, 1, [["Latest action", "Workbook Health", "FAILED", "SAMPLE", "", ""]]);
  }
  const bodies = [];
  entry.tables.forEach((table) => {
    const column = columnNumber(table.startColumn);
    const body = syntheticBody(context, entry.name, table);
    write(sheet, table.titleRow, column, [[table.title, ...Array(table.headers.length - 1).fill("")]]);
    write(sheet, table.headerRow, column, [table.headers, ...body]);
    bodies.push({ table, column, body });
  });
  return { sheet, bodies };
}

export function ledgerSheets(context, shape) {
  const BT = context.BT;
  return shape.ledgers.sheets.map((name) => {
    const account = BT.SourceRegistry.allAccounts().find((entry) => entry.destinationTab === name);
    const headers = BT.Schema.businessHeadersForAccount(account.accountId).concat(BT.Schema.auditFields);
    return { account, sheet: new Sheet(name, [[name], headers]), headers };
  });
}

// Builds the DEV-shaped workbook: the three project sheets exactly as exported, the ten ledgers in
// canonical row-1 title/row-2 header form, and unrelated sheets. Every native table keeps an
// arbitrary (exported) name so identity cannot depend on names.
export function buildDevWorkbook(context, options = {}) {
  const shape = loadWorkbookShape();
  const projects = shape.projectSheets.map((entry) => ({ entry, ...buildProjectSheet(context, entry) }));
  const ledgers = options.ledgers === false ? [] : ledgerSheets(context, shape);
  const unrelated = shape.unrelatedSheets.map((name, index) => {
    const sheet = new Sheet(name, [["SAMPLE unrelated", index + 1]]);
    sheet.formulas = [["", `='${shape.ledgers.sheets[0]}'!A2`]];
    return sheet;
  });
  const spreadsheet = new Spreadsheet([...projects.map((project) => project.sheet), ...ledgers.map((ledger) => ledger.sheet), ...unrelated]);
  projects.forEach(({ sheet, bodies }) => bodies.forEach(({ table, column, body }) => {
    if (table.nativeName) nativeTable(spreadsheet, sheet, table.nativeName, column, table.headerRow, table.headers, Math.max(body.length, table.bodyRows ? 1 : 0));
  }));
  ledgers.forEach((ledger, index) => nativeTable(spreadsheet, ledger.sheet, `Table${index + 1}`, 1, 2, ledger.headers, 0));
  return { shape, spreadsheet, projects, ledgers, unrelated };
}

const productionFixturePath = path.join(path.dirname(fileURLToPath(import.meta.url)), "fixtures", "production-workbook-shape.json");

export function loadProductionShape() {
  return JSON.parse(fs.readFileSync(productionFixturePath, "utf8"));
}

const dateHeaders = new Set(["Date", "Posted Date", "Transaction Date", "Post Date", "Run Date", "Settlement Date"]);
const numberHeaders = new Set(["Amount", "Debit", "Credit", "Quantity", "Price ($)", "Commission ($)", "Fees ($)", "Accrued Interest ($)",
  "Amount ($)", "Fees", "Total", "Exchange Rate", "Balance"]);

// A synthetic transaction row that the ledger's source adapter can parse.
export function syntheticLedgerRow(headers, index) {
  return headers.map((header) => {
    if (dateHeaders.has(header)) return `04/${String(index + 1).padStart(2, "0")}/2026`;
    if (numberHeaders.has(header)) return -(index + 1) * 1.25;
    if (header === "Account Number") return "1234";
    return `SAMPLE ${header} ${index + 1}`;
  });
}

// Builds the production-shaped workbook: ten ledgers with row-1 headers and synthetic rows, native
// tables at A1 under neutral names (none on Alpha, some extending past the data), unrelated sheets
// with a formula, and no Budget Tracker sheets.
export function buildProductionWorkbook(context, options = {}) {
  const shape = loadProductionShape();
  const rows = options.rows ?? 3;
  const ledgers = shape.ledgers.map((entry) => {
    const account = context.BT.SourceRegistry.allAccounts().find((item) => item.destinationTab === entry.name);
    const body = Array.from({ length: rows }, (_, index) => syntheticLedgerRow(entry.headers, index));
    return { entry, account, sheet: new Sheet(entry.name, [entry.headers.slice(), ...body]), headers: entry.headers.slice() };
  });
  const unrelated = shape.unrelatedSheets.map((name, index) => {
    const sheet = new Sheet(name, [["SAMPLE unrelated", index + 1]]);
    sheet.formulas = [["", "=A1"]];
    return sheet;
  });
  const spreadsheet = new Spreadsheet([...unrelated, ...ledgers.map((ledger) => ledger.sheet)]);
  spreadsheet.nativeTables = [];
  ledgers.forEach(({ entry, sheet }) => {
    if (!entry.table) return;
    nativeTable(spreadsheet, sheet, entry.table.nativeName, 1, 1, entry.headers, rows + entry.table.trailingBlankRows);
  });
  return { shape, spreadsheet, ledgers, unrelated };
}
