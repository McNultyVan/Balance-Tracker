import assert from "node:assert/strict";
import crypto from "node:crypto";
import { loadAppsScript } from "./load-apps-script.mjs";

export function utilities() {
  return {
    DigestAlgorithm: { SHA_256: "SHA_256" },
    Charset: { UTF_8: "UTF_8" },
    computeDigest: (_algorithm, value) => [...crypto.createHash("sha256").update(value).digest()].map((v) => v > 127 ? v - 256 : v),
    formatDate: (date, _zone, format) => format === "yyyy-MM-dd" ? date.toISOString().slice(0, 10) : "2026-09-14T12:00:00Z"
  };
}

export class Range {
  constructor(sheet, row, column, rows, columns) {
    Object.assign(this, { sheet, row: row - 1, column: column - 1, rows, columns });
  }
  getValues() {
    return Array.from({ length: this.rows }, (_, rowOffset) => Array.from({ length: this.columns }, (_, columnOffset) => this.sheet.values[this.row + rowOffset]?.[this.column + columnOffset] ?? ""));
  }
  getFormulas() {
    return Array.from({ length: this.rows }, (_, rowOffset) => Array.from({ length: this.columns }, (_, columnOffset) => this.sheet.formulas[this.row + rowOffset]?.[this.column + columnOffset] ?? ""));
  }
  setValues(values) {
    assert.equal(values.length, this.rows, "setValues row count must match range");
    values.forEach((sourceRow, rowOffset) => {
      assert.equal(sourceRow.length, this.columns, "setValues columns must match range");
      const targetRow = this.row + rowOffset;
      while (this.sheet.values.length <= targetRow) this.sheet.values.push([]);
      sourceRow.forEach((value, columnOffset) => { this.sheet.values[targetRow][this.column + columnOffset] = value; });
    });
    return this;
  }
  clearContent() {
    while (this.sheet.values.length < this.row + this.rows) this.sheet.values.push([]);
    for (let row = 0; row < this.rows; row += 1) {
      for (let column = 0; column < this.columns; column += 1) {
        this.sheet.values[this.row + row][this.column + column] = "";
      }
    }
    return this;
  }
  setWrap() { return this; }
  setFontWeight(weight) {
    this.sheet.boldCells ||= new Map();
    for (let row = 0; row < this.rows; row += 1) {
      for (let column = 0; column < this.columns; column += 1) {
        this.sheet.boldCells.set(`${this.row + row + 1},${this.column + column + 1}`, weight);
      }
    }
    return this;
  }
  setBorder() { return this; }
}

let nextSheetId = 1;

export class Sheet {
  constructor(name, values) {
    this.name = name;
    this.values = values.map((row) => row.slice());
    this.formulas = [];
    this.maxColumns = 26;
    this.maxRows = 1000;
    this.frozenRows = 0;
    this.hiddenColumns = new Set();
    this.sheetId = nextSheetId++;
  }
  getName() { return this.name; }
  setName(name) { this.name = name; return this; }
  getSheetId() { return this.sheetId; }
  getParent() { return this.parent; }
  getLastRow() { return this.values.reduce((last, row, index) => row.some((value) => value !== "") ? index + 1 : last, 0); }
  getLastColumn() { return this.values.reduce((last, row) => Math.max(last, row.length), 0); }
  getMaxColumns() { return Math.max(this.maxColumns, this.getLastColumn()); }
  getMaxRows() { return Math.max(this.maxRows, this.getLastRow()); }
  insertRowsAfter(row, count) {
    assert.equal(row, this.getMaxRows());
    this.maxRows = row + count;
  }
  insertColumnsAfter(column, count) {
    assert.equal(column, this.getMaxColumns());
    this.maxColumns = column + count;
  }
  insertRowsBefore(row, count) {
    this.values.splice(row - 1, 0, ...Array.from({ length: count }, () => []));
    this.formulas.splice(row - 1, 0, ...Array.from({ length: count }, () => []));
    this.maxRows += count;
    // Native tables at or below the inserted rows move down with them, as in Sheets.
    (this.parent?.nativeTables || []).forEach((table) => {
      if (table.range.sheetId !== this.sheetId || table.range.startRowIndex < row - 1) return;
      table.range.startRowIndex += count;
      table.range.endRowIndex += count;
    });
  }
  setColumnWidth() {}
  getRange(row, column, rows, columns) { return new Range(this, row, column, rows, columns); }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  appendRow(row) { this.values.push(row.slice()); }
  hideColumns(column, count = 1) {
    for (let index = column; index < column + count; index += 1) this.hiddenColumns.add(index);
  }
  isColumnHiddenByUser(column) { return this.hiddenColumns.has(column); }
  getFilter() { return this.basicFilter || null; }
  hideSheet() {}
  setFrozenRows(rows) { this.frozenRows = rows; }
  getFrozenRows() { return this.frozenRows; }
  clearContents() { this.values = []; }
  clear() { this.values = []; }
}

export class Spreadsheet {
  constructor(sheets) { this.sheets = sheets; this.sheets.forEach((sheet) => { sheet.parent = this; }); }
  getName() { return "Sample Workbook"; }
  getSheetByName(name) { return this.sheets.find((sheet) => sheet.name === name) || null; }
  getSheets() { return this.sheets; }
  getId() { return "dev-sheet"; }
  insertSheet(name) { const sheet = new Sheet(name, [[]]); sheet.parent = this; this.sheets.push(sheet); return sheet; }
  deleteSheet(sheet) { this.sheets = this.sheets.filter((item) => item !== sheet); }
}

export function makeContext(overrides = {}) {
  const values = {};
  const properties = {
    getProperty: (key) => values[key] ?? null,
    setProperty: (key, value) => { values[key] = value; },
    deleteProperty: (key) => { delete values[key]; }
  };
  return loadAppsScript({ Utilities: utilities(), PropertiesService: { getScriptProperties: () => properties }, ...overrides });
}

