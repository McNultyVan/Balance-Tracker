import assert from "node:assert/strict";
import test from "node:test";
import fs from "node:fs";
import { Sheet, Spreadsheet, makeContext } from "./sheet-mocks.mjs";

function seededConfigSheet(context) {
  return new Sheet(context.BT.Config.configSheet, context.BT.Setup.configRows());
}

function advancedSheets(spreadsheet) {
  return { Spreadsheets: { get: () => ({
    sheets: spreadsheet.getSheets().map((sheet) => ({ properties: { sheetId: sheet.getSheetId(), title: sheet.getName() }, tables: [] }))
  }) } };
}

function seedProjectTable(sheet, column, title, headers, rows = []) {
  sheet.getRange(1, column, 1, headers.length).setValues([[title, ...Array(headers.length - 1).fill("")]]);
  sheet.getRange(2, column, 1, headers.length).setValues([Array(headers.length).fill("")]);
  sheet.getRange(3, column, rows.length + 1, headers.length).setValues([Array.from(headers), ...rows]);
}

function seededStatusSheet(context, rows = {}) {
  const status = new Sheet(context.BT.Config.statusSheet, [["Dashboard"]]);
  seedProjectTable(status, context.BT.Reporting.tableColumns.history, "Action history", context.BT.Tables.historyHeaders, rows.history || []);
  seedProjectTable(status, context.BT.Reporting.tableColumns.review, "Import review cases", context.BT.Tables.reviewHeaders, rows.review || []);
  seedProjectTable(status, context.BT.Reporting.tableColumns.log, "Audit log", context.BT.Setup.logHeaders, rows.log || []);
  return status;
}

function clonedSheet(sheet) {
  return new Sheet(sheet.name, sheet.values);
}

function sectionDataRow(sheet, marker) {
  return sheet.values.findIndex((row) => row[0] === marker) + 2;
}

test("document lock releases when callback fails", () => {
  let released = false;
  const context = makeContext({ LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => { released = true; } }) } });
  assert.throws(() => context.BT.Util.withDocumentLock(() => { throw new Error("failure"); }), /failure/);
  assert.equal(released, true);
});

test("ledger writer batch-appends mapped business and audit values", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("beta_skyline");
  const headers = context.BT.Schema.headersFor(adapter);
  const sheet = new Sheet("Beta Skyline", [headers]);
  const fields = { transaction_date: "2026-04-01", posted_date: "2026-04-02", description: "SAMPLE", category: "Travel", transaction_type: "Sale", amount: -5, memo: "" };
  const record = Object.assign({ adapter, fields, sourceFileHash: "hash", sourceFileName: "sample.csv", sourceRow: 2, importedAt: "2026-09-14T12:00:00Z" }, context.BT.Identity.decorate(adapter, fields, 1));
  const inspection = context.BT.LedgerWriter.inspect(new Spreadsheet([sheet]), adapter);
  const write = context.BT.LedgerWriter.append(inspection, [record]);
  assert.equal(write.count, 1);
  assert.equal(sheet.values[1][headers.indexOf("Description")], "SAMPLE");
  assert.doesNotThrow(() => context.BT.LedgerWriter.verify(inspection, write, [record]));
});

function writtenLedger(context, historicalRows) {
  const adapter = context.BT.SourceRegistry.bySourceFormatId("alpha");
  const headers = context.BT.Schema.headersFor(adapter);
  const record = (index) => {
    const fields = { posted_date: "2026-01-01", reference_id: `REF-${index}`, payee: "SAMPLE", address: "", amount: -index };
    return Object.assign({ adapter, fields, sourceFileHash: "hash", sourceFileName: "sample.csv", sourceRow: index + 1, importedAt: "2026-09-14T12:00:00Z" }, context.BT.Identity.decorate(adapter, fields, 1));
  };
  const history = Array.from({ length: historicalRows }, (_, index) => context.BT.LedgerWriter.rowValues(headers, record(index + 1000)));
  const sheet = new Sheet("Alpha", [headers, ...history]);
  const inspection = context.BT.LedgerWriter.inspect(new Spreadsheet([sheet]), adapter);
  return { adapter, headers, sheet, inspection, records: [record(1), record(2)] };
}

test("post-write verification reads only the written rows and advances the ledger in memory", () => {
  const context = makeContext();
  const { sheet, inspection, records } = writtenLedger(context, 300);
  const write = context.BT.LedgerWriter.append(inspection, records);
  const getRange = sheet.getRange.bind(sheet);
  const reads = [];
  sheet.getRange = (row, column, rows, columns) => { reads.push([row, rows]); return getRange(row, column, rows, columns); };
  const advanced = context.BT.LedgerWriter.verify(inspection, write, records);
  assert.deepEqual(reads, [[302, 2]], "only the two written rows are read back");
  assert.equal(advanced.region.lastDataRow, 303);
  assert.equal(inspection.region.lastDataRow, 301, "the analyzed inspection is not mutated");
  sheet.getRange = getRange;
  const next = context.BT.LedgerWriter.append(advanced, records.map((record) => ({ ...record, recordId: `${record.recordId}-next` })));
  assert.equal(next.startRow, 304, "a later write starts below the verified rows");
});

test("post-write verification fails on missing, altered, or exposing written rows", () => {
  const context = makeContext();
  const { headers, sheet, inspection, records } = writtenLedger(context, 3);
  const write = context.BT.LedgerWriter.append(inspection, records);
  const saved = JSON.stringify(sheet.values);
  sheet.values[write.startRow] = headers.map(() => "");
  assert.throws(() => context.BT.LedgerWriter.verify(inspection, write, records), /POST_WRITE_ROW_COUNT_MISMATCH/);
  sheet.values = JSON.parse(saved);
  sheet.values[write.startRow - 1][headers.indexOf("Record ID")] = "other";
  assert.throws(() => context.BT.LedgerWriter.verify(inspection, write, records), /POST_WRITE_VERIFICATION_FAILED/);
  sheet.values = JSON.parse(saved);
  const exposing = { ...inspection, headers: ["Account Number", ...headers.slice(1)] };
  sheet.values[write.startRow - 1][0] = "1234567890";
  assert.throws(() => context.BT.LedgerWriter.verify(exposing, write, records), /POST_WRITE_PRIVACY_FAILURE/);
  sheet.values = JSON.parse(saved);
  sheet.values[1][headers.indexOf("Record ID")] = sheet.values[2][headers.indexOf("Record ID")];
  assert.doesNotThrow(() => context.BT.LedgerWriter.verify(inspection, write, records), "historical rows are the audit's concern, not Import's");
});

// An Import over a real stored plan whose collaborators (workbook, Drive, ledger writes) are stubbed.
// Each entry names a source format; its target is that format's ledger.
function stubbedImport(formats, options = {}) {
  const context = makeContext({ BT_BUILD_ID: "build-a", LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) } });
  const BT = context.BT;
  const targets = {};
  const files = formats.map((sourceFormatId, index) => {
    const adapter = BT.SourceRegistry.bySourceFormatId(sourceFormatId);
    targets[adapter.destinationTab] = { destinationTab: adapter.destinationTab, stableLedgerKey: adapter.stableLedgerKey, accountId: adapter.accountId,
      sheetId: 1, headerRow: 1, headers: ["Header"], tableId: null, lastDataRow: 1, tableLastRow: 1, dataThrough: options.dataThrough || null };
    return { fileId: `file-${index}`, hash: `hash-${index}`, safeName: `sample-${index}.csv`, status: "READY", reason: "", affectedRows: "",
      accountId: adapter.accountId, sourceFormatId, target: adapter.destinationTab, dataThrough: null, duplicateCount: 0,
      rows: [2], adjustedRows: [], recordIdsDigest: "", keptOverlaps: options.keptOverlaps || [] };
  });
  BT.ImportApproval.save({ schema: 1, buildId: options.buildId || "build-a", analyzedAt: "2026-09-14T12:00:00Z", targets, files });
  BT.Util.requireInstallationSpreadsheet = () => ({});
  BT.Setup.routingConfiguration = () => ({ accounts: {}, sourceFormats: {}, rules: [] });
  BT.Tables.metadata = () => null;
  BT.ImportApproval.verifyTarget = () => ({ stale: false, sheet: {}, table: null });
  BT.ImportApproval.verifySource = (entry) => ({ id: entry.fileId, hash: entry.hash, safeName: entry.safeName, file: {} });
  BT.ImportController.approvedRecords = (entry) => {
    const adapter = BT.SourceRegistry.bySourceFormatId(entry.sourceFormatId);
    const dates = (options.dates || [])[Number(entry.fileId.split("-")[1])] || [null];
    return { adapter, records: dates.map((date) => ({ fields: { [adapter.dataThroughField]: date } })), keptOverlaps: entry.keptOverlaps };
  };
  BT.Backup.create = () => ({ id: "backup" });
  BT.LedgerWriter.append = () => ({ count: 1, startRow: 2 });
  BT.LedgerWriter.verify = (inspection) => inspection;
  BT.DuplicateLedger.append = () => 0;
  BT.DriveInbox.moveProcessed = () => {};
  BT.DriveInbox.moveRejected = () => {};
  BT.Reporting.appendLog = () => {};
  BT.Reporting.show = () => {};
  return context;
}

function importedDataThrough(formats, options) {
  const run = stubbedImport(formats, options);
  run.BT.LedgerWriter.dataThrough = () => assert.fail("Import never rescans ledger dates");
  if (options.beforeImport) options.beforeImport(run);
  const result = run.BT.ImportController.importApproved(true);
  const adapter = run.BT.SourceRegistry.bySourceFormatId(formats[0]);
  return { result, property: run.BT.Util.getScriptProperties().getProperty(run.BT.Config.dataThroughPrefix + adapter.stableLedgerKey) };
}

test("Data Through starts from the analyzed ledger date and only successful writes raise it", () => {
  const emptyLedger = importedDataThrough(["alpha"], { dates: [["2026-03-01", "2026-03-05"]] });
  assert.equal(emptyLedger.property, "2026-03-05", "an empty ledger takes the imported file's latest date");
  const olderFile = importedDataThrough(["alpha"], { dataThrough: "2026-06-30", dates: [["2026-03-01"]] });
  assert.equal(olderFile.property, "2026-06-30", "an older export never lowers it");
  const newerFile = importedDataThrough(["alpha"], { dataThrough: "2026-06-30", dates: [["2026-07-02"]] });
  assert.equal(newerFile.property, "2026-07-02");
  const twoFiles = importedDataThrough(["alpha", "alpha"], { dataThrough: "2026-01-01", dates: [["2026-05-01"], ["2026-04-01"]] });
  assert.deepEqual(JSON.parse(JSON.stringify(twoFiles.result.results.map((item) => item.dataThrough))), ["2026-05-01", "2026-05-01"], "a later, older file keeps the higher date");
  assert.equal(twoFiles.property, "2026-05-01");
  const failedSecond = importedDataThrough(["alpha", "alpha"], { dataThrough: "2026-01-01", dates: [["2026-02-01"], ["2026-09-01"]],
    beforeImport: (run) => {
      let writes = 0;
      run.BT.LedgerWriter.append = () => { writes += 1; if (writes === 2) throw new Error("WRITE_FAILED"); return { count: 1, startRow: 2 }; };
    } });
  assert.deepEqual(JSON.parse(JSON.stringify(failedSecond.result.results.map((item) => item.status))), ["SUCCESS", "FAILED"]);
  assert.equal(failedSecond.property, "2026-02-01", "a failed write does not advance it");
  const movePending = importedDataThrough(["alpha"], { dataThrough: "2026-01-01", dates: [["2026-08-01"]],
    beforeImport: (run) => { run.BT.DriveInbox.moveProcessed = () => { throw new Error("MOVE_FAILED"); }; } });
  assert.equal(movePending.result.results[0].status, "SUCCESS_MOVE_PENDING");
  assert.equal(movePending.property, "2026-08-01", "the ledger write happened, so Data Through advances");
});

test("an approved plan from another build fails before backup or writes", () => {
  const context = stubbedImport(["alpha"], { buildId: "build-old" });
  context.BT.Backup.create = () => assert.fail("backup must not run");
  context.BT.LedgerWriter.append = () => assert.fail("no ledger write");
  assert.throws(() => context.BT.ImportController.importApproved(true), /IMPORT_APPROVAL_STALE/);
});

function approvalStore(overrides = {}) {
  const context = makeContext({ BT_BUILD_ID: "build-a", ...overrides });
  const properties = context.BT.Util.getScriptProperties();
  const manifest = (files = 1) => ({ schema: 1, buildId: context.BT.Util.getBuildId(), analyzedAt: "2026-09-14T12:00:00Z", targets: {},
    files: Array.from({ length: files }, (_, index) => ({ fileId: `file-${index}`, safeName: `Sample ${index} — café.csv`, status: "READY", rows: [2, 3] })) });
  const chunks = () => { const keys = []; for (let index = 0; properties.getProperty(context.BT.ImportApproval.chunkKey(index)) !== null; index += 1) keys.push(index); return keys.length; };
  return { context, BT: context.BT, properties, manifest, chunks };
}

test("approved analysis round-trips through one or several bounded chunks", () => {
  const { BT, manifest, chunks } = approvalStore();
  const small = manifest();
  assert.equal(BT.ImportApproval.save(small).chunks, 1);
  assert.deepEqual(JSON.parse(JSON.stringify(BT.ImportApproval.load())), small);
  BT.ImportApproval.chunkBytes = 60;
  const large = manifest(6);
  const saved = BT.ImportApproval.save(large);
  assert.ok(saved.chunks > 5);
  assert.equal(chunks(), saved.chunks);
  assert.deepEqual(JSON.parse(JSON.stringify(BT.ImportApproval.load())), large, "non-ASCII names survive escaping");
  for (let index = 0; index < saved.chunks; index += 1) {
    const chunk = BT.Util.getScriptProperties().getProperty(BT.ImportApproval.chunkKey(index));
    assert.ok(Buffer.byteLength(chunk, "utf8") <= 60, "every chunk is within the byte bound");
  }
  BT.ImportApproval.chunkBytes = 8000;
  BT.ImportApproval.save(small);
  assert.equal(chunks(), 1, "a later, smaller analysis leaves no older chunks behind");
  assert.deepEqual(JSON.parse(JSON.stringify(BT.ImportApproval.load())), small);
});

test("a missing, damaged, other-build, or absent approved analysis is rejected", () => {
  const { context, BT, properties, manifest } = approvalStore();
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_MISSING/);
  BT.ImportApproval.chunkBytes = 60;
  BT.ImportApproval.save(manifest(3));
  const second = properties.getProperty(BT.ImportApproval.chunkKey(1));
  properties.setProperty(BT.ImportApproval.chunkKey(1), second.replace(/.$/, (character) => character === "x" ? "y" : "x"));
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_INVALID/, "a corrupted chunk fails the content hash");
  properties.setProperty(BT.ImportApproval.chunkKey(1), second);
  assert.doesNotThrow(() => BT.ImportApproval.load());
  properties.deleteProperty(BT.ImportApproval.chunkKey(1));
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_INVALID/, "a missing chunk");
  BT.ImportApproval.save(manifest(3));
  context.BT_BUILD_ID = "build-b";
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_STALE/, "another build's analysis");
  BT.ImportApproval.clear();
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_MISSING/);
});

test("a failed approved-analysis write leaves no approval and no partial chunks", () => {
  const { BT, properties, manifest, chunks } = approvalStore();
  BT.ImportApproval.chunkBytes = 60;
  BT.ImportApproval.save(manifest(1));
  const setProperty = properties.setProperty;
  let writes = 0;
  properties.setProperty = (key, value) => { writes += 1; if (writes === 3) throw new Error("QUOTA"); return setProperty(key, value); };
  assert.throws(() => BT.ImportApproval.save(manifest(4)), /QUOTA/);
  properties.setProperty = setProperty;
  assert.throws(() => BT.ImportApproval.load(), /IMPORT_APPROVAL_MISSING/, "the earlier approval was replaced, not kept");
  assert.equal(chunks(), 0);
  BT.ImportApproval.maxBytes = 100;
  assert.throws(() => BT.ImportApproval.save(manifest(4)), /IMPORT_APPROVAL_TOO_LARGE/);
  assert.equal(chunks(), 0);
});

test("privacy filtering preserves transaction evidence and protects account access", () => {
  const context = makeContext();
  const sanitizer = context.BT.Sanitizer;
  const receipt = "memo 123456789012 token ABCD1234EFGH5678 merchant";
  assert.equal(sanitizer.redact(receipt), receipt);
  assert.equal(sanitizer.redact("account 1234-5678-9012-3456 merchant"), "account [redacted] merchant");
  assert.equal(sanitizer.redact("account 1234.5678.9012 merchant"), "account [redacted] merchant");
  assert.equal(sanitizer.redact("routing: 123456789 password: hunter2 receipt 123456789012"), "routing: [redacted] password: [redacted] receipt 123456789012");
  assert.equal(context.BT.Util.sanitizeFileName("Receipt-123456789012-ABCD1234EFGH5678.csv"), "Receipt-123456789012-ABCD1234EFGH5678.csv");
  const longName = `Receipt-${"9".repeat(180)}.csv`;
  assert.equal(context.BT.Util.sanitizeFileName(longName), longName);
  assert.equal(sanitizer.redact("TRANSFERRED FROM VS Z26-7111111-1 (Cash)"), "TRANSFERRED FROM VS 11-1 (Cash)");
  assert.equal(sanitizer.redact("FROM Z32-111111 ID TX-123456789012"), "FROM 1111 ID TX-123456789012");
  const delta = context.BT.SourceRegistry.bySourceFormatId("delta");
  const mapped = context.BT.Adapters.mapFields(delta, { "Run Date": "04/01/2026", Account: "SAMPLE", "Account Number": "Z26-7111111-1", Action: "BUY", Symbol: "SAMP", Description: "SAMPLE", Type: "Cash", "Price ($)": "1", Quantity: "1", "Commission ($)": "0", "Fees ($)": "0", "Accrued Interest ($)": "0", "Amount ($)": "-1", "Settlement Date": "04/03/2026" });
  assert.equal(mapped.account_last4, "11-1");
});

test("Inbox plans are stable and reconcile overlap and same-content files sequentially", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("beta_skyline");
  const sheet = new Sheet(adapter.destinationTab, [context.BT.Schema.headersFor(adapter)]);
  const spreadsheet = new Spreadsheet([sheet]);
  const firstText = "Transaction Date,Post Date,Description,Category,Type,Amount,Memo\n01/01/2026,01/02/2026,SAMPLE A,Other,Sale,-1.00,";
  const overlapText = `${firstText}\n01/03/2026,01/04/2026,SAMPLE B,Food,Sale,-2.00,`;
  const files = [
    { id: "3", hash: "b", name: "beta-b.csv", safeName: "beta-b.csv", text: overlapText },
    { id: "2", hash: "a", name: "beta-copy.csv", safeName: "beta-copy.csv", text: firstText },
    { id: "1", hash: "a", name: "beta-a.csv", safeName: "beta-a.csv", text: firstText }
  ];
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  context.BT.Setup.verifyWorkbook = () => true;
  context.BT.Setup.routingConfiguration = () => ({ accounts: {}, sourceFormats: {}, rules: [] });
  context.BT.Reporting.successfulFileHashes = () => ({});
  context.BT.DriveInbox.list = () => context.BT.DriveInbox.sorted(files.slice());
  const first = context.BT.ImportController.plan();
  assert.deepEqual(first.files.map((plan) => plan.source.id), ["1", "2", "3"]);
  assert.deepEqual(first.files.map((plan) => plan.newRecords.length), [1, 0, 1]);
  assert.equal(first.files[1].reason, "SAME_INBOX_CONTENT_DUPLICATE");
  context.BT.DriveInbox.list = () => context.BT.DriveInbox.sorted(files.slice().reverse());
  const outcome = (plan) => plan.files.map((file) => [file.source.id, file.reason || "", file.newRecords.map((record) => record.recordId)]);
  assert.deepEqual(outcome(context.BT.ImportController.plan()), outcome(first), "Inbox listing order does not change the plan");
});

test("identifier ambiguity and weak occurrences carry across files for one ledger only", () => {
  const context = makeContext();
  const alpha = context.BT.SourceRegistry.bySourceFormatId("alpha");
  const beta = context.BT.SourceRegistry.bySourceFormatId("beta_skyline");
  const alphaHeaders = context.BT.Schema.headersFor(alpha);
  const historical = { posted_date: "2026-01-01", reference_id: "REF-1", payee: "SAMPLE A", address: "", amount: -10 };
  const alphaSheet = new Sheet(alpha.destinationTab, [alphaHeaders, context.BT.LedgerWriter.rowValues(alphaHeaders,
    Object.assign({ adapter: alpha, fields: historical }, context.BT.Identity.decorate(alpha, historical, 1)))]);
  const betaSheet = new Sheet(beta.destinationTab, [context.BT.Schema.headersFor(beta)]);
  const spreadsheet = new Spreadsheet([alphaSheet, betaSheet]);
  const alphaCsv = (...rows) => ["Posted Date,Reference Number,Payee,Address,Amount", ...rows].join("\n");
  const betaRow = "01/01/2026,01/02/2026,SAMPLE COFFEE,Food,Sale,-3.00,";
  const files = [
    { id: "1", hash: "h1", name: "alpha-1.csv", safeName: "alpha-1.csv", text: alphaCsv("01/01/2026,REF-1,SAMPLE B,,-20.00", "01/02/2026,REF-2,SAMPLE D,,-5.00") },
    { id: "2", hash: "h2", name: "alpha-2.csv", safeName: "alpha-2.csv", text: alphaCsv("01/01/2026,REF-1,SAMPLE C,,-30.00", "01/01/2026,REF-1,SAMPLE A,,-10.00") },
    { id: "3", hash: "h1", name: "alpha-3.csv", safeName: "alpha-3.csv", text: alphaCsv("01/01/2026,REF-1,SAMPLE B,,-20.00", "01/02/2026,REF-2,SAMPLE D,,-5.00") },
    { id: "4", hash: "h4", name: "beta-1.csv", safeName: "beta-1.csv", text: ["Transaction Date,Post Date,Description,Category,Type,Amount,Memo", betaRow, betaRow].join("\n") },
    { id: "5", hash: "h5", name: "beta-2.csv", safeName: "beta-2.csv", text: ["Transaction Date,Post Date,Description,Category,Type,Amount,Memo", betaRow, betaRow, betaRow].join("\n") }
  ];
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  context.BT.Setup.verifyWorkbook = () => true;
  context.BT.Setup.routingConfiguration = () => ({ accounts: {}, sourceFormats: {}, rules: [] });
  context.BT.Reporting.successfulFileHashes = () => ({});
  context.BT.DriveInbox.list = () => context.BT.DriveInbox.sorted(files.slice());
  const plan = context.BT.ImportController.plan();
  const byId = Object.fromEntries(plan.files.map((file) => [file.source.id, file]));
  const outcome = (file) => [file.source.id, file.reason || "", file.newRecords.length, file.duplicateCount, (file.keptOverlaps || []).length];
  assert.deepEqual(JSON.parse(JSON.stringify(plan.files.map(outcome))), [
    ["1", "", 2, 0, 1],
    ["3", "SAME_INBOX_CONTENT_DUPLICATE", 0, 2, 0],
    ["2", "", 1, 1, 0],
    ["4", "", 2, 0, 0],
    ["5", "", 1, 2, 0]
  ]);
  assert.equal(byId["1"].keptOverlaps[0].existing.ledgerRow, 2, "the unique identifier's kept overlap names the historical row");
  assert.deepEqual(JSON.parse(JSON.stringify(byId["2"].classified.map((item) => item.status))), ["NEW", "DUPLICATE"],
    "the second file sees the ambiguity the first introduced: its new transaction is kept, not an overlap, and the exact row is skipped");
  assert.deepEqual(JSON.parse(JSON.stringify(byId["5"].classified.map((item) => item.status))), ["DUPLICATE", "DUPLICATE", "NEW"],
    "weak occurrences planned by an earlier file count for a later one");

  // The same rows in one file classify exactly as they did across two.
  files.splice(0, 5, { id: "1", hash: "h1", name: "alpha-1.csv", safeName: "alpha-1.csv",
    text: alphaCsv("01/01/2026,REF-1,SAMPLE B,,-20.00", "01/02/2026,REF-2,SAMPLE D,,-5.00", "01/01/2026,REF-1,SAMPLE C,,-30.00", "01/01/2026,REF-1,SAMPLE A,,-10.00") });
  const single = context.BT.ImportController.plan();
  assert.deepEqual(JSON.parse(JSON.stringify(single.files[0].classified.map((item) => item.status))), ["KEPT_OVERLAP", "NEW", "NEW", "DUPLICATE"]);
});

test("a failed ledger write blocks dependent files but not another ledger", () => {
  const context = stubbedImport(["beta_skyline", "beta_skyline", "alpha"]);
  const beta = context.BT.SourceRegistry.bySourceFormatId("beta_skyline");
  context.BT.LedgerWriter.append = (inspection) => {
    if (inspection.adapter.destinationTab === beta.destinationTab) throw new Error("WRITE_FAILED");
    return { count: 1, startRow: 2 };
  };
  const result = context.BT.ImportController.importApproved(true);
  assert.deepEqual(JSON.parse(JSON.stringify(result.results.map((item) => item.status))), ["FAILED", "DEPENDENT_FILE_BLOCKED", "SUCCESS"]);
});

test("a verified write with a failed Drive move remains successful identity evidence", () => {
  const context = stubbedImport(["alpha"]);
  context.BT.DriveInbox.moveProcessed = () => { throw new Error("MOVE_FAILED"); };
  let logged;
  context.BT.Reporting.appendLog = (entry) => { logged = entry; };
  const result = context.BT.ImportController.importApproved(true);
  assert.equal(result.results[0].status, "SUCCESS_MOVE_PENDING");
  assert.equal(logged.status, "SUCCESS_MOVE_PENDING");
});

test("backup retention ignores unrelated files", () => {
  const context = makeContext();
  const files = Array.from({ length: 12 }, (_, index) => ({
    name: `Backup — Sample Workbook — Import — 20260914-${String(index).padStart(6, "0")}`,
    getName() { return this.name; }, getDateCreated: () => new Date(index), setTrashed() { this.trashed = true; }
  }));
  const unrelated = { getName: () => "Family photo", getDateCreated: () => new Date(0), setTrashed: () => assert.fail("unrelated file must not be trashed") };
  const iterator = [...files, unrelated][Symbol.iterator]();
  context.BT.Backup.trim({ getFiles: () => ({ hasNext: () => { const next = iterator.next(); iterator.current = next; return !next.done; }, next: () => iterator.current.value }) });
  assert.equal(files.filter((file) => file.trashed).length, 2);
});

test("backup create failure stops before any copy is reopened", () => {
  const source = new Spreadsheet([new Sheet("Sample Ledger", [["Header"], ["source"]])]);
  const context = makeContext({
    DriveApp: { getFolderById: () => ({ getFiles: () => ({ hasNext: () => false }) }), getFileById: () => ({ makeCopy: () => { throw new Error("DRIVE_QUOTA"); } }) },
    SpreadsheetApp: { openById: () => assert.fail("backup must not be reopened") }
  });
  context.BT.Util.getScriptProperties().setProperty(context.BT.Config.backupsFolderIdProperty, "folder");
  assert.throws(() => context.BT.Backup.create(source, "Import"), /BACKUP_CREATE_FAILED/);
});

test("backup create rejects a copy without an ID", () => {
  const source = new Spreadsheet([new Sheet("Sample Ledger", [["Header"]])]);
  const context = makeContext({
    DriveApp: { getFolderById: () => ({}), getFileById: () => ({ makeCopy: () => ({ getId: () => "" }) }) }
  });
  context.BT.Util.getScriptProperties().setProperty(context.BT.Config.backupsFolderIdProperty, "folder");
  assert.throws(() => context.BT.Backup.create(source, "Import"), /BACKUP_CREATE_FAILED/);
});

test("backup create requires the backups folder property", () => {
  const source = new Spreadsheet([new Sheet("Sample Ledger", [["Header"]])]);
  const context = makeContext({
    DriveApp: { getFolderById: () => assert.fail("no folder lookup"), getFileById: () => assert.fail("no copy without a folder") }
  });
  assert.throws(() => context.BT.Backup.create(source, "Import"), /BACKUP_FOLDER_NOT_CONFIGURED/);
});

test("pre-change backup remains usable when old backup cleanup is unavailable", () => {
  const source = new Spreadsheet([new Sheet("Sample Ledger", [["Header"], ["source"]])]);
  const backupFile = { getId: () => "backup", getName: () => "pre-change backup" };
  const context = makeContext({
    DriveApp: { getFolderById: () => ({}), getFileById: () => ({ makeCopy: () => backupFile }) },
    SpreadsheetApp: { openById: () => assert.fail("backup must not be reopened") }
  });
  context.BT.Util.getScriptProperties().setProperty(context.BT.Config.backupsFolderIdProperty, "folder");
  context.BT.Backup.trim = () => { throw new Error("DELETE_NOT_ALLOWED"); };
  const result = context.BT.Backup.create(source, "Import");
  assert.equal(result.id, "backup");
  assert.equal(result.retentionSkipped, true);
});

test("history and data tables calculate bounded retention without pruning open review cases", () => {
  const context = makeContext();
  const datedRows = (count, width, timestampColumn) => Array.from({ length: count }, (_, index) => {
    const row = Array(width).fill("");
    row[timestampColumn] = `2026-09-${String(index + 1).padStart(4, "0")}`;
    return row;
  });
  const history = [Array.from(context.BT.Tables.historyHeaders), ...datedRows(101, context.BT.Tables.historyHeaders.length, 0)];
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.retentionPlan("history", history))), { deleteIndexes: [0], blocked: false });

  const logHeaders = Array.from(context.BT.Setup.logHeaders);
  const log = [logHeaders, ...datedRows(2001, logHeaders.length, logHeaders.indexOf("Timestamp"))];
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.retentionPlan("log", log))), { deleteIndexes: [0], blocked: false });

  const duplicateHeaders = context.BT.DuplicateLedger.headers();
  const duplicates = [duplicateHeaders, ...datedRows(2001, duplicateHeaders.length, duplicateHeaders.indexOf("Import Date"))];
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.retentionPlan("duplicates", duplicates))), { deleteIndexes: [0], blocked: false });

  const reviewHeaders = Array.from(context.BT.Tables.reviewHeaders);
  const state = reviewHeaders.indexOf("State");
  const lastSeen = reviewHeaders.indexOf("Last Seen");
  const openRows = datedRows(2001, reviewHeaders.length, lastSeen).map((row) => { row[state] = "OPEN"; return row; });
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.retentionPlan("review", [reviewHeaders, ...openRows]))), { deleteIndexes: [], blocked: true });
  openRows[0][state] = "RESOLVED";
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.retentionPlan("review", [reviewHeaders, ...openRows]))), { deleteIndexes: [0], blocked: false });
});

test("configuration seeding is normalized, self-explanatory, and idempotent", () => {
  const context = makeContext();
  const sheet = new Sheet(context.BT.Config.configSheet, [[]]);
  const expected = context.BT.SourceRegistry.allAccounts().length + context.BT.SourceRegistry.all().length + context.BT.SourceRegistry.defaultDetectionRules().length;
  assert.equal(context.BT.Setup.seedConfig(sheet), expected);
  assert.equal(context.BT.Setup.seedConfig(sheet), 0);
  assert.equal(sheet.values[0][0], context.BT.Setup.configSections.accounts);
  assert.equal(sheet.values[0][6], context.BT.Setup.configSections.sourceFormats);
  assert.equal(sheet.values[0][14], context.BT.Setup.configSections.rules);
  assert.equal(sheet.values[1][14], "");
  assert.equal(sheet.values[2][14], "Source Format ID");
  assert.deepEqual(sheet.values.filter((row) => row[14] === "alpha").map((row) => row[16]), ["alpha", "alphabank"]);
  assert.doesNotThrow(() => context.BT.Setup.validateConfig(sheet));
  assert.equal(sheet.values[0][20], "Column Guide");
  assert.ok(sheet.values.every((row) => [4, 5, 12, 13, 18, 19].every((column) => row[column] === "")), "one-column spacers stay blank");
});

test("four-column Accounts rows bind accounts by destination tab", () => {
  const context = makeContext();
  const config = new Sheet(context.BT.Config.configSheet, context.BT.Setup.horizontalRows());
  assert.deepEqual(Array.from(config.values[2].slice(0, 4)), ["Account ID", "Destination Workbook", "Destination Tab", "Enabled"]);
  const configuration = context.BT.Setup.validateConfig(config);
  assert.equal(configuration.accounts.alpha.stableLedgerKey, "Alpha");
  assert.equal(configuration.accounts.alpha.destinationTab, "Alpha");
  assert.equal(configuration.accounts.alpha.installedSheetId, null);
  const wrongWorkbook = new Sheet(context.BT.Config.configSheet, context.BT.Setup.horizontalRows());
  wrongWorkbook.values[3][1] = "Other";
  assert.throws(() => context.BT.Setup.validateConfig(wrongWorkbook), /INVALID_CONFIG_DESTINATION_WORKBOOK/);
});

test("production Setup preview on a blank workbook performs no writes", () => {
  const unrelated = new Sheet("Unrelated", [["keep"]]);
  const spreadsheet = new Spreadsheet([unrelated]);
  const before = JSON.stringify(unrelated.values);
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    Sheets: advancedSheets(spreadsheet)
  });
  const preview = context.BT.ProductionSetup.preview();
  assert.equal(preview.status, "PREVIEW");
  assert.equal(preview.ledgerPlans.length, 0);
  for (const name of [context.BT.Config.configSheet, context.BT.Config.statusSheet, context.BT.Config.duplicateSheet]) {
    assert.ok(preview.actions.some((action) => action.code === "CREATE_PROJECT_SHEET" && action.target === name));
  }
  assert.equal(JSON.stringify(unrelated.values), before);
  assert.equal(spreadsheet.getSheets().length, 1);
});

test("production Setup discovers supported existing ledgers and leaves missing accounts disabled", () => {
  const contextForSchema = makeContext();
  const adapter = contextForSchema.BT.SourceRegistry.bySourceFormatId("alpha");
  const ledger = new Sheet("Alpha", [contextForSchema.BT.Schema.businessHeadersForAccount("alpha")]);
  const unrelated = new Sheet("Unrelated", [["keep"]]);
  const spreadsheet = new Spreadsheet([ledger, unrelated]);
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    Sheets: advancedSheets(spreadsheet)
  });
  assert.equal(adapter.accountId, "alpha");
  const preview = context.BT.ProductionSetup.preview();
  assert.equal(preview.configuration.accounts.alpha.enabled, true);
  assert.equal(Object.values(preview.configuration.accounts).filter((account) => account.enabled).length, 1);
  assert.deepEqual(JSON.parse(JSON.stringify(preview.ledgerPlans.map((plan) => plan.account.accountId))), ["alpha"]);
  assert.deepEqual(unrelated.values, [["keep"]]);
});

test("production Setup plans a canonical ledger only for an explicitly enabled missing account", () => {
  const contextForRows = makeContext();
  const rows = contextForRows.BT.Setup.horizontalRows();
  const accountIds = new Set(contextForRows.BT.SourceRegistry.allAccounts().map((account) => account.accountId));
  rows.forEach((row) => { if (accountIds.has(row[0])) row[3] = row[0] === "alpha"; });
  const config = new Sheet(contextForRows.BT.Config.configSheet, rows);
  const spreadsheet = new Spreadsheet([config]);
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    Sheets: advancedSheets(spreadsheet)
  });
  const preview = context.BT.ProductionSetup.preview();
  assert.deepEqual(JSON.parse(JSON.stringify(preview.ledgerPlans.map((plan) => [plan.account.accountId, plan.action]))), [["alpha", "CREATE_LEDGER"]]);
});

test("production Setup cancellation never invokes confirmed mutation", () => {
  const calls = [];
  const ui = { ButtonSet: { YES_NO: "YES_NO" }, Button: { YES: "YES", NO: "NO" }, alert: () => "NO" };
  const context = makeContext({
    SpreadsheetApp: { getUi: () => ui, getActiveSpreadsheet: () => ({ toast: () => {} }) }
  });
  context.BT.Setup.run = (confirmed) => {
    calls.push(confirmed);
    if (confirmed) assert.fail("confirmed Setup must not run after cancellation");
    return { status: "PREVIEW", summary: ["CREATE_CONFIGURATION"] };
  };
  assert.equal(context.btSetupOrRepairConfiguration().status, "CANCELLED");
  assert.deepEqual(calls, [false]);
});

test("production Setup preview requires native Sheets table support before mutation", () => {
  const unrelated = new Sheet("Unrelated", [["keep"]]);
  const spreadsheet = new Spreadsheet([unrelated]);
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet }
  });
  assert.throws(() => context.BT.ProductionSetup.preview(), /ADVANCED_SHEETS_REQUIRED/);
  assert.deepEqual(unrelated.values, [["keep"]]);
  assert.equal(spreadsheet.getSheets().length, 1);
});

test("production Setup preview reports an incompatible default-named ledger without adopting it", () => {
  const spreadsheet = new Spreadsheet([new Sheet("Alpha", [["Not a supported ledger"]])]);
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    Sheets: advancedSheets(spreadsheet)
  });
  const preview = context.BT.ProductionSetup.preview();
  assert.equal(preview.configuration.accounts.alpha.enabled, false);
  assert.equal(preview.ledgerPlans.length, 0);
  assert.ok(preview.summary.includes("LEDGER_NOT_ADOPTED: Alpha (UNRECOGNIZED_LEDGER_SCHEMA)"));
  assert.deepEqual(spreadsheet.getSheetByName("Alpha").values, [["Not a supported ledger"]]);
  assert.equal(spreadsheet.getSheets().length, 1);
});

test("production Setup preview plans a rebuild of an incompatible application-owned sheet without mutating it", () => {
  const duplicate = new Sheet("_Budget Tracker Duplicates", [["Unrelated content"]]);
  const spreadsheet = new Spreadsheet([duplicate]);
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    Sheets: advancedSheets(spreadsheet)
  });
  const preview = context.BT.ProductionSetup.preview();
  assert.ok(preview.summary.includes("REBUILD_PROJECT_SHEET: _Budget Tracker Duplicates"));
  assert.deepEqual(duplicate.values, [["Unrelated content"]]);
  assert.equal(spreadsheet.getSheets().length, 1);
});

test("unrelated-sheet verification protects names, formulas, and native tables", () => {
  const unrelated = new Sheet("Unrelated", [[1]]);
  unrelated.formulas = [["=1"]];
  const spreadsheet = new Spreadsheet([unrelated]);
  const context = makeContext();
  let tables = [{ tableId: "unrelated-table", name: "Unrelated table", range: { sheetId: unrelated.getSheetId() } }];
  context.BT.Tables.metadata = () => ({ sheets: [{ properties: { sheetId: unrelated.getSheetId() }, tables }] });

  let snapshot = context.BT.ProductionSetup.snapshotUnrelated(spreadsheet, []);
  unrelated.name = "Renamed";
  assert.throws(() => context.BT.ProductionSetup.verifyUnrelated(spreadsheet, snapshot), /UNRELATED_SHEET_RENAMED/);

  unrelated.name = "Unrelated";
  snapshot = context.BT.ProductionSetup.snapshotUnrelated(spreadsheet, []);
  unrelated.formulas = [[""]];
  assert.throws(() => context.BT.ProductionSetup.verifyUnrelated(spreadsheet, snapshot), /UNRELATED_FORMULA_STRUCTURE_CHANGED/);

  unrelated.formulas = [["=1"]];
  snapshot = context.BT.ProductionSetup.snapshotUnrelated(spreadsheet, []);
  tables = [{ tableId: "changed-table", name: "Changed", range: { sheetId: unrelated.getSheetId() } }];
  assert.throws(() => context.BT.ProductionSetup.verifyUnrelated(spreadsheet, snapshot), /UNRELATED_TABLE_METADATA_CHANGED/);

  tables = [{ tableId: "unrelated-table", name: "Unrelated table", range: { sheetId: unrelated.getSheetId() } }];
  snapshot = context.BT.ProductionSetup.snapshotUnrelated(spreadsheet, []);
  unrelated.formulas = [["=#REF!"]];
  assert.throws(() => context.BT.ProductionSetup.verifyUnrelated(spreadsheet, snapshot), /FORMULA_REFERENCE_FAILURE/);
});

test("confirmed no-change Setup invalidates stale import approval", () => {
  const context = makeContext();
  const spreadsheet = new Spreadsheet([]);
  context.BT.Util.withDocumentLock = (callback) => callback();
  context.BT.ProductionSetup.preview = () => ({ spreadsheet, actions: [], rejectedLedgers: [] });
  let reported;
  context.BT.Reporting.show = (_title, rows) => { reported = rows; };
  context.BT.Util.bindInstallationSpreadsheet = () => spreadsheet;
  context.BT.Util.getScriptProperties().setProperty(context.BT.Config.approvalProperty, "stale");
  context.BT.ImportApproval.save({ schema: 1, buildId: context.BT.Util.getBuildId(), analyzedAt: "2026-09-14T12:00:00Z", targets: {}, files: [] });
  assert.equal(context.BT.ProductionSetup.apply().actions, 0);
  assert.equal(context.BT.Util.getScriptProperties().getProperty(context.BT.Config.approvalProperty), null);
  assert.throws(() => context.BT.ImportApproval.load(), /IMPORT_APPROVAL_MISSING/, "Setup also removes the stored plan");
  assert.equal(reported[0].details, "No repairs required");
});

test("post-write failure reporting carries the pre-change recovery backup", () => {
  const context = makeContext();
  let captured;
  context.BT.Reporting.show = (_title, _rows, options) => { captured = options; };
  const error = new Error("LEDGER_FIELD_VALUE_MISMATCH");
  error.backup = { id: "backup-id", name: "pre-change backup" };
  assert.equal(context.BT.Reporting.failure("Setup", error), "LEDGER_FIELD_VALUE_MISMATCH");
  assert.equal(captured.backup.id, "backup-id");
  assert.match(captured.nextAction, /pre-change backup/);
});

test("post-write failure reporting preserves warnings collected before the throw", () => {
  const context = makeContext();
  let capturedRows;
  context.BT.Reporting.show = (_title, rows) => { capturedRows = rows; };
  const error = new Error("UNRELATED_SHEET_CHANGED");
  error.projectSheetWarnings = [
    { item: "_Budget Tracker Duplicates / Kept duplicate candidates", status: "WARNING", details: "NATIVE_TABLE_SKIPPED: create table" },
    { item: "Alpha", status: "BLOCKED", details: "NATIVE_TABLE_REQUIRED" }
  ];
  context.BT.Reporting.failure("Setup", error);
  assert.equal(capturedRows.length, 3, "a Alpha/Duplicates warning collected earlier is not erased by a later failure");
  assert.equal(capturedRows[0].status, "WARNING");
  assert.equal(capturedRows[1].status, "BLOCKED");
  assert.equal(capturedRows[2].status, "FAILED");
});

test("production Setup backup failure prevents workbook mutation", () => {
  const unrelated = new Sheet("Unrelated", [["keep"]]);
  const spreadsheet = new Spreadsheet([unrelated]);
  const folders = [];
  const parent = {
    getFoldersByName: () => ({ hasNext: () => false }),
    createFolder: (name) => { const folder = { getId: () => `folder-${folders.length}`, name }; folders.push(folder); return folder; }
  };
  const context = makeContext({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    DriveApp: { getFileById: () => ({ getParents: () => ({ hasNext: () => true, next: () => parent }) }) },
    Sheets: advancedSheets(spreadsheet)
  });
  context.BT.Backup.create = () => { throw new Error("BACKUP_CREATE_FAILED"); };
  const before = JSON.stringify(unrelated.values);
  assert.throws(() => context.BT.ProductionSetup.apply(), /BACKUP_CREATE_FAILED/);
  assert.equal(JSON.stringify(unrelated.values), before);
  assert.equal(spreadsheet.getSheets().length, 1);
});

test("installed workbook verification requires only enabled ledgers", () => {
  const context = makeContext();
  const rows = context.BT.Setup.horizontalRows();
  context.BT.SourceRegistry.allAccounts().forEach((account, index) => { rows[index + 3][3] = account.accountId === "alpha"; });
  const config = new Sheet(context.BT.Config.configSheet, rows);
  const alpha = new Sheet("Alpha", [context.BT.Schema.headersFor(context.BT.SourceRegistry.bySourceFormatId("alpha"))]);
  const spreadsheet = new Spreadsheet([config, alpha]);
  assert.equal(context.BT.Setup.verifyWorkbook(spreadsheet).requiredLedgerCount, 1);
});

test("horizontal configuration accepts a blank spacer before its headers", () => {
  const context = makeContext();
  const sheet = seededConfigSheet(context);
  sheet.values.splice(1, 0, Array(22).fill(""));
  assert.doesNotThrow(() => context.BT.Setup.validateConfig(sheet));
});

test("existing configuration gains spacing without changing edited rules", () => {
  const context = makeContext();
  const sheet = seededConfigSheet(context);
  sheet.values.push(["northbank_checking", "ACCOUNT_LAST4", "0000", true]);
  for (const marker of ["Column Guide", ...Object.values(context.BT.Setup.configSections)].reverse()) {
    const index = sheet.values.findIndex((row) => row[0] === marker);
    sheet.values.splice(index - 1, 1);
  }
  const before = sheet.values.filter((row) => row.some((value) => value !== ""));
  assert.equal(context.BT.Setup.configSpacing(sheet).length, 4);
  context.BT.Setup.ensureConfigSpacing(sheet);
  assert.equal(context.BT.Setup.configSpacing(sheet).length, 0);
  assert.deepEqual(sheet.values.filter((row) => row.some((value) => value !== "")), before);
  assert.equal(context.BT.Setup.validateConfig(sheet).rules.at(-1).evidenceValue, "0000");
  context.BT.Setup.ensureConfigSpacing(sheet);
  assert.deepEqual(sheet.values.filter((row) => row.some((value) => value !== "")), before);
});

test("configuration spacing refuses formulas before inserting rows", () => {
  const context = makeContext();
  const sheet = seededConfigSheet(context);
  const marker = sheet.values.findIndex((row) => row[0] === "Column Guide");
  sheet.values.splice(marker - 1, 1);
  sheet.formulas[0] = ["=1"];
  const before = sheet.values.map((row) => row.slice());
  assert.throws(() => context.BT.Setup.ensureConfigSpacing(sheet), /PROJECT_CONFIG_FORMULA_UNSUPPORTED/);
  assert.deepEqual(sheet.values, before);
});

test("configuration accepts one synthetic last-four rule per row", () => {
  const context = makeContext();
  const sheet = seededConfigSheet(context);
  sheet.values.push(["northbank_checking", "ACCOUNT_LAST4", "0000", true]);
  const configuration = context.BT.Setup.validateConfig(sheet);
  assert.deepEqual(JSON.parse(JSON.stringify(configuration.rules.at(-1))), { sourceFormatId: "northbank_checking", evidenceType: "ACCOUNT_LAST4", evidenceValue: "0000", enabled: true });
});

test("horizontal configuration migration preserves edited switches and last-four rules", () => {
  const context = makeContext();
  const sheet = seededConfigSheet(context);
  sheet.values.find((row) => row[0] === "alpha")[3] = false;
  sheet.values.push(["delta_cc", "ACCOUNT_LAST4", "11-1", true]);
  context.BT.Setup.reformatConfig(sheet);
  const migrated = context.BT.Setup.validateConfig(sheet);
  assert.equal(migrated.accounts.alpha.enabled, false);
  assert.equal(migrated.rules.at(-1).evidenceValue, "11-1");
  assert.equal(sheet.values[0][14], context.BT.Setup.configSections.rules);
  assert.equal(sheet.values[1][14], "");
  assert.equal(sheet.values[2][14], "Source Format ID");
});

test("configuration rejects unknown references and developer-owned field changes", () => {
  const context = makeContext();
  const seeded = seededConfigSheet(context);
  const accountRow = sectionDataRow(seeded, context.BT.Setup.configSections.accounts);
  const formatRow = sectionDataRow(seeded, context.BT.Setup.configSections.sourceFormats);

  const unknownAccount = clonedSheet(seeded);
  unknownAccount.values[accountRow][0] = "unknown";
  assert.throws(() => context.BT.Setup.validateConfig(unknownAccount), /INVALID_CONFIG_ACCOUNT/);

  const invalidDestination = clonedSheet(seeded);
  invalidDestination.values[accountRow][2] = "_Budget Tracker Reserved";
  assert.throws(() => context.BT.Setup.validateConfig(invalidDestination), /INVALID_CONFIG_DESTINATION/);

  const unknownFormat = clonedSheet(seeded);
  unknownFormat.values[formatRow][0] = "unknown";
  assert.throws(() => context.BT.Setup.validateConfig(unknownFormat), /INVALID_CONFIG_SOURCE_FORMAT/);

  const changedIdentity = clonedSheet(seeded);
  changedIdentity.values[formatRow][4] = "different";
  assert.throws(() => context.BT.Setup.validateConfig(changedIdentity), /INVALID_CONFIG_SOURCE_FORMAT_DEFINITION/);
});

test("configuration rejects duplicate and conflicting detection evidence", () => {
  const context = makeContext();
  const seeded = seededConfigSheet(context);

  const duplicate = clonedSheet(seeded);
  duplicate.values.push(["alpha", "FILENAME_CONTAINS", "alpha", true]);
  assert.throws(() => context.BT.Setup.validateConfig(duplicate), /DUPLICATE_CONFIG_RULE/);

  const conflicting = clonedSheet(seeded);
  conflicting.values.push(["gamma_depot", "FILENAME_CONTAINS", "alpha", true]);
  assert.throws(() => context.BT.Setup.validateConfig(conflicting), /CONFLICTING_CONFIG_RULE/);

  const disabledOwner = clonedSheet(seeded);
  disabledOwner.values.find((row) => row[0] === "gamma_depot")[3] = false;
  disabledOwner.values.push(["gamma_depot", "FILENAME_CONTAINS", "alpha", true]);
  assert.doesNotThrow(() => context.BT.Setup.validateConfig(disabledOwner));

  const last4 = clonedSheet(seeded);
  last4.values.push(["northbank_checking", "ACCOUNT_LAST4", "0000", true]);
  last4.values.push(["northbank_grocer", "ACCOUNT_LAST4", "0000", true]);
  assert.throws(() => context.BT.Setup.validateConfig(last4), /AMBIGUOUS_CONFIG_LAST4/);

  const invalidType = clonedSheet(seeded);
  invalidType.values.push(["alpha", "HEADER_GUESS", "value", true]);
  assert.throws(() => context.BT.Setup.validateConfig(invalidType), /INVALID_CONFIG_EVIDENCE_TYPE/);

  const combinedValues = clonedSheet(seeded);
  combinedValues.values.push(["alpha", "FILENAME_CONTAINS", "alpha|alphabank", true]);
  assert.throws(() => context.BT.Setup.validateConfig(combinedValues), /INVALID_CONFIG_EVIDENCE_LIST/);

  const unknownRuleFormat = clonedSheet(seeded);
  unknownRuleFormat.values.push(["unknown", "FILENAME_CONTAINS", "value", true]);
  assert.throws(() => context.BT.Setup.validateConfig(unknownRuleFormat), /INVALID_CONFIG_RULE_SOURCE_FORMAT/);

  const invalidLast4 = clonedSheet(seeded);
  invalidLast4.values.push(["northbank_checking", "ACCOUNT_LAST4", "12345", true]);
  assert.throws(() => context.BT.Setup.validateConfig(invalidLast4), /INVALID_CONFIG_LAST4/);

  const privateIdentifier = clonedSheet(seeded);
  privateIdentifier.values.push(["alpha", "FILENAME_CONTAINS", "account-123456789", true]);
  assert.throws(() => context.BT.Setup.validateConfig(privateIdentifier), /INVALID_CONFIG_PRIVATE_IDENTIFIER/);
  const transactionIdentifier = clonedSheet(seeded);
  transactionIdentifier.values.push(["alpha", "FILENAME_CONTAINS", "receipt-123456789", true]);
  assert.doesNotThrow(() => context.BT.Setup.validateConfig(transactionIdentifier));
});

test("obsolete six-column configuration is rejected with a migration error", () => {
  const context = makeContext();
  const legacy = new Sheet(context.BT.Config.configSheet, [["Adapter", "Target Sheet", "Account Alias", "Last Four", "Filename Evidence", "Enabled"]]);
  assert.throws(() => context.BT.Setup.validateConfig(legacy), /LEGACY_CONFIG_SCHEMA_UNSUPPORTED/);
});

test("health audit ignores optional audit columns, partial audit metadata, and wholly blank columns", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("alpha");
  const headers = context.BT.Schema.headersFor(adapter);
  const row = ["01/01/2026", "REF-1", "SAMPLE", "", "-1"];
  while (row.length < headers.length) row.push("");
  row[headers.indexOf("Record ID")] = "partial";
  const spreadsheet = new Spreadsheet([new Sheet("Alpha", [headers, row])]);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  const codes = context.BT.HealthAudit.scan().findings.map((finding) => finding.code);
  ["MISSING_AUDIT_COLUMNS", "MISSING_AUDIT_METADATA", "PARTIAL_AUDIT_METADATA", "MISSING_RECORD_ID", "INCONSISTENT_AUDIT_METADATA",
    "WHOLLY_BLANK_COLUMN", "DATA_THROUGH_MISMATCH", "FORMULA_IN_LEDGER_BODY"].forEach((code) => assert.equal(codes.includes(code), false, code));
});

test("health audit accepts persisted weak occurrences reused across source files", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("gamma_depot");
  const headers = context.BT.Schema.headersFor(adapter);
  const shared = { transaction_date: "2026-05-01", description: "SAMPLE STORE", debit: 86.97, credit: "", account_holder: "SAMPLE MEMBER" };
  const record = (status, occurrence, sourceFileName) => {
    const fields = { ...shared, status };
    return Object.assign({ adapter, fields, sourceFileHash: `hash-${sourceFileName}`, sourceFileName,
      sourceRow: occurrence + 1, importedAt: "2026-09-24T04:22:05Z" }, context.BT.Identity.decorate(adapter, fields, occurrence));
  };
  const existing = [record("Cleared", 1, "first.csv"), record("NOT", 2, "first.csv")];
  const incoming = record("Pending", 2, "second.csv");
  const classified = context.BT.Identity.reconcile([incoming], existing);
  assert.equal(classified[0].status, "KEPT_OVERLAP");
  const rows = existing.concat(classified[0].row).map((item) => context.BT.LedgerWriter.rowValues(headers, item));
  const sheet = new Sheet("Gamma Depot", [headers, ...rows]);
  const spreadsheet = new Spreadsheet([sheet]);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;

  const audit = context.BT.HealthAudit.scan();
  assert.deepEqual(JSON.parse(JSON.stringify(audit.findings.filter((finding) => finding.sheet === "Gamma Depot" && finding.severity !== "INFO"))), []);
});

test("historical rows sharing a persisted Record ID are not health findings", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("alpha");
  const headers = context.BT.Schema.headersFor(adapter);
  const first = Array(headers.length).fill("");
  first[headers.indexOf("Record ID")] = "shared-id";
  first[headers.indexOf("Payload Hash")] = "payload-a";
  const second = first.slice();
  second[headers.indexOf("Payload Hash")] = "payload-b";
  const spreadsheet = new Spreadsheet([new Sheet("Alpha", [headers, first, second])]);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  const codes = context.BT.HealthAudit.scan().findings.map((item) => item.code);
  ["SHARED_LEDGER_IDENTIFIER", "EXACT_DUPLICATE_RECORD", "WEAK_IDENTITY_COLLISION_GROUP", "IDENTITY_CONFLICT"].forEach((code) => assert.equal(codes.includes(code), false, code));
});

test("privacy repair requires a pre-change backup before any ledger write", () => {
  const context = makeContext({ LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) } });
  context.BT.Util.requireDevSpreadsheet = () => ({});
  context.BT.Sanitizer.planPrivacy = () => [{ changed: 1, changes: [{ row: 2, column: 1, value: "1234" }], changedRows: [2],
    sheet: { getRange: () => assert.fail("ledger write before backup") } }];
  context.BT.Sanitizer.planExternal = () => [];
  context.BT.Backup.create = () => { throw new Error("BACKUP_CREATE_FAILED"); };
  assert.throws(() => context.BT.Sanitizer.privacyCheck(), /BACKUP_CREATE_FAILED/);
});

test("privacy plan repairs Delta memo while preserving other transaction tokens", () => {
  const context = makeContext();
  const sheets = context.BT.SourceRegistry.ledgerSheetNames().map((name) => {
    const adapter = context.BT.SourceRegistry.all().find((item) => item.destinationTab === name);
    const headers = context.BT.Schema.headersFor(adapter);
    if (name !== "Delta CC") return new Sheet(name, [headers]);
    const row = Array(headers.length).fill("");
    row[headers.indexOf("Date")] = "2026-05-01";
    row[headers.indexOf("Memo")] = "TRANSFERRED FROM VS Z26-7111111-1 ID TX-123456789012";
    row[headers.indexOf("Amount")] = -1;
    return new Sheet(name, [headers, row]);
  });
  const plan = context.BT.Sanitizer.planPrivacy(new Spreadsheet(sheets));
  const delta = plan.find((item) => item.name === "Delta CC");
  assert.equal(delta.changed, 1);
  assert.equal(JSON.stringify(delta.changes), JSON.stringify([{ row: 2, column: delta.headers.indexOf("Memo") + 1, value: "TRANSFERRED FROM VS 11-1 ID TX-123456789012" }]));
});

test("privacy action repairs once after backup and repeat is read-only", () => {
  const context = makeContext({ LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) } });
  const sheets = context.BT.SourceRegistry.ledgerSheetNames().map((name) => {
    const adapter = context.BT.SourceRegistry.all().find((item) => item.destinationTab === name);
    const headers = context.BT.Schema.headersFor(adapter);
    if (name !== "Delta CC") return new Sheet(name, [headers]);
    const row = Array(headers.length).fill("");
    row[headers.indexOf("Date")] = "2026-05-01";
    row[headers.indexOf("Memo")] = "TRANSFERRED FROM VS Z26-7111111-1";
    row[headers.indexOf("Amount")] = -1;
    return new Sheet(name, [headers, row]);
  });
  const spreadsheet = new Spreadsheet(sheets);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  context.BT.Reporting.show = () => {};
  let backups = 0;
  context.BT.Backup.create = () => { backups += 1; return { id: "verified" }; };
  assert.equal(context.BT.Sanitizer.privacyCheck().repairedCells, 1);
  assert.equal(context.BT.Sanitizer.privacyCheck().repairedCells, 0);
  assert.equal(backups, 1);
});

test("account suffix in CSV content routes shared headers without a filename hint", () => {
  const context = makeContext();
  const headers = ["Date", "Transaction", "Name", "Memo", "Amount"];
  const configuration = { accounts: {}, sourceFormats: {}, rules: [
    { sourceFormatId: "delta_cc", evidenceType: "ACCOUNT_LAST4", evidenceValue: "11-1", enabled: true }
  ] };
  const selected = context.BT.SourceRegistry.detect(headers, "export.csv", configuration, true,
    [["05/01/2026", "DEBIT", "SAMPLE", "TRANSFERRED FROM VS Z26-7111111-1", "-1"]]);
  assert.equal(selected.sourceFormatId, "delta_cc");
});

test("kept-overlap table persists rows and leaves missing source fields blank", () => {
  const context = makeContext();
  const ledger = new Sheet("Alpha", [["Alpha up to 20260501"]]);
  const spreadsheet = new Spreadsheet([ledger]);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  const filePlan = { inspection: { sheet: ledger }, source: { safeName: "sample.csv" },
    adapter: { destinationTab: "Alpha" }, keptOverlaps: [{ row: { importedAt: "2026-09-19", sourceRow: 2,
      fields: { reference_id: "REF-1", amount: -2 } }, existing: { ledgerRow: 3 },
      differences: { amount: { old: -1, incoming: -2 } } }] };
  assert.equal(context.BT.DuplicateLedger.append(filePlan), 1);
  const sheet = spreadsheet.getSheetByName(context.BT.Config.duplicateSheet);
  const before = JSON.stringify(sheet.values);
  context.BT.DuplicateLedger.ensure(spreadsheet);
  assert.equal(JSON.stringify(sheet.values), before);
  assert.equal(sheet.values[3][1], "Inbox/sample.csv");
  assert.equal(sheet.values[3][sheet.values[2].indexOf("memo")], "");
  assert.deepEqual(JSON.parse(sheet.values[3][6]), { amount: { old: "-1", incoming: "-2" } });
});

test("kept-overlap rows read the ledger title once per file", () => {
  const context = makeContext();
  const ledger = new Sheet("Alpha", [["Alpha up to 20260501"]]);
  const spreadsheet = new Spreadsheet([ledger]);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  const getRange = ledger.getRange.bind(ledger);
  let titleReads = 0;
  ledger.getRange = (row, column, rows, columns) => { if (row === 1 && column === 1 && rows === 1 && columns === 1) titleReads += 1; return getRange(row, column, rows, columns); };
  const overlap = (sourceRow) => ({ row: { importedAt: "2026-09-19", sourceRow, fields: { reference_id: `REF-${sourceRow}`, amount: -2 } },
    existing: { ledgerRow: sourceRow + 1 }, differences: { amount: { old: -1, incoming: -2 } } });
  const filePlan = { inspection: { sheet: ledger }, source: { safeName: "sample.csv" }, adapter: { destinationTab: "Alpha" }, keptOverlaps: [overlap(2), overlap(3), overlap(4)] };
  assert.equal(context.BT.DuplicateLedger.append(filePlan), 3);
  assert.equal(titleReads, 1);
  const sheet = spreadsheet.getSheetByName(context.BT.Config.duplicateSheet);
  assert.deepEqual(sheet.values.slice(3, 6).map((row) => row[3]), ["Alpha up to 20260501", "Alpha up to 20260501", "Alpha up to 20260501"]);
});

test("kept-overlap table accepts spacer rows before its headers", () => {
  const context = makeContext();
  const headers = context.BT.DuplicateLedger.headers();
  const sheet = new Sheet(context.BT.Config.duplicateSheet, [
    ["Kept duplicate candidates"].concat(headers.slice(1).map(() => "")),
    Array(headers.length).fill(""),
    headers
  ]);
  const spreadsheet = new Spreadsheet([sheet]);
  assert.equal(context.BT.DuplicateLedger.ensure(spreadsheet), sheet);
});

test("Import no longer rewrites the ledger title; existing title text is frozen", () => {
  const context = makeContext();
  assert.equal(context.BT.LedgerWriter.updateTitle, undefined, "the title-rewriting function was removed");
  const adapter = context.BT.SourceRegistry.bySourceFormatId("gamma_depot");
  const headers = context.BT.Schema.headersFor(adapter);
  const dateColumn = headers.indexOf("Date");
  const oldRow = Array(headers.length).fill("");
  oldRow[dateColumn] = "2026-05-29";
  const newer = Array(headers.length).fill("");
  newer[dateColumn] = "2026-05-01";
  const sheet = new Sheet("Gamma Depot", [["Gamma Depot CC up to 20260529"], headers, oldRow, newer]);
  context.BT.LedgerWriter.inspect(new Spreadsheet([sheet]), adapter);
  assert.equal(sheet.values[0][0], "Gamma Depot CC up to 20260529", "_Budget Tracker is the sole freshness display now");
});

test("historical same-ID different-payload ledger remains readable", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("alpha");
  const headers = context.BT.Schema.headersFor(adapter);
  const row = Array(headers.length).fill("");
  row[headers.indexOf("Record ID")] = "same-id";
  row[headers.indexOf("Payload Hash")] = "payload-a";
  const other = row.slice();
  other[headers.indexOf("Payload Hash")] = "payload-b";
  const sheet = new Sheet("Alpha", [headers, row, other]);
  const inspection = context.BT.LedgerWriter.inspect(new Spreadsheet([sheet]), adapter);
  assert.equal(context.BT.LedgerWriter.existingIdentity(inspection).length, 2);
});

test("historical identity hashes only each row's fingerprint and Record ID", () => {
  let digests = 0;
  const base = makeContext().Utilities;
  const context = makeContext({ Utilities: { ...base, computeDigest: (...args) => { digests += 1; return base.computeDigest(...args); } } });
  const adapter = context.BT.SourceRegistry.bySourceFormatId("gamma_depot");
  const headers = context.BT.Schema.headersFor(adapter);
  const fields = { status: "Cleared", transaction_date: "2026-05-01", description: "SAMPLE STORE", debit: 1, credit: "", account_holder: "SAMPLE MEMBER" };
  const records = [1, 2, 3].map((occurrence) => Object.assign({ adapter, fields, sourceRow: occurrence + 1 }, context.BT.Identity.decorate(adapter, fields, occurrence)));
  const sheet = new Sheet("Gamma Depot", [headers, ...records.map((record) => context.BT.LedgerWriter.rowValues(headers, record))]);
  const inspection = context.BT.LedgerWriter.inspect(new Spreadsheet([sheet]), adapter);
  digests = 0;
  const existing = context.BT.LedgerWriter.existingIdentity(inspection);
  assert.equal(digests, 6, "one fingerprint and one Record ID per row, no Payload Hash");
  assert.deepEqual(JSON.parse(JSON.stringify(existing.map((row) => row.recordId))), records.map((record) => record.recordId), "weak occurrences keep their Record IDs");
  assert.ok(existing.every((row) => row.payloadHash === undefined));
});

test("a fifteen-column Wallet ledger keeps each format's identity once the four-column format also fits it", () => {
  const context = makeContext();
  const { BT } = context;
  const wallet4 = BT.SourceRegistry.bySourceFormatId("wallet_4");
  const wallet15 = BT.SourceRegistry.bySourceFormatId("wallet_15");
  const headers = BT.Schema.headersFor(wallet15);
  const parse = (adapter, name) => BT.Adapters.parseWithAdapter(fs.readFileSync(`tests/fixtures/${name}`, "utf8"), adapter).records
    .map((record) => Object.assign(record, { adapter }));
  const legacy = parse(wallet15, "wallet-legacy.csv");
  const fourColumn = parse(wallet4, "wallet-transactions.csv");
  assert.equal(headers.includes("Description"), false);
  const sheet = new Sheet("Wallet CC", [headers, ...legacy.concat(fourColumn).map((record) => BT.LedgerWriter.rowValues(headers, record))]);
  assert.equal(sheet.values[legacy.length + 1][headers.indexOf("Name")], "Sample payment", "the four-column description is written to Name");
  const inspection = BT.LedgerWriter.inspect(new Spreadsheet([sheet]), wallet4);
  assert.deepEqual(Array.from(inspection.missingBusiness), [], "no Description column is required");
  const existing = BT.LedgerWriter.existingIdentity(inspection);
  assert.deepEqual(existing.map((row) => row.identityBasis),
    legacy.map(() => "transaction_id + status + transaction_type + time").concat(fourColumn.map(() => "transaction_id")));
  const again = parse(wallet15, "wallet-legacy.csv").concat(parse(wallet4, "wallet-transactions.csv"));
  assert.deepEqual(BT.Identity.reconcile(again, existing).map((result) => result.status), again.map(() => "DUPLICATE"),
    "re-importing either format is idempotent");
});

test("identical no-source-ID content across different exports is skipped", () => {
  const context = makeContext();
  const adapter = context.BT.SourceRegistry.bySourceFormatId("beta_skyline");
  const fields = { transaction_date: "2026-01-01", posted_date: "2026-01-02", description: "SAMPLE", amount: -4, transaction_type: "Sale", memo: "", category: "" };
  const row = Object.assign({ identityConfidence: "WEAK", sourceFileHash: "new-file", fields }, context.BT.Identity.decorate(adapter, fields, 1));
  const existing = [{ recordId: row.recordId, payloadHash: row.payloadHash, sourceFileHash: "old-file", identityConfidence: "WEAK", ledgerRow: 2 }];
  assert.equal(context.BT.Identity.reconcile([row], existing)[0].status, "DUPLICATE");
});

test("review record redacts account access values and avoids duplicate cases", () => {
  const context = makeContext();
  const sheet = seededStatusSheet(context);
  context.BT.Util.requireDevSpreadsheet = () => new Spreadsheet([sheet]);
  const entry = { ledger: "Delta", reason: "IDENTITY_CONFLICT", existingRow: 2, sourceHash: "hash", sourceRow: 3,
    existingValues: { "Account Number": "1234567890123456", Description: "SAMPLE" }, incomingValues: { memo: "account 1234567890123456" } };
  assert.equal(context.BT.Review.append(entry).created, true);
  assert.equal(context.BT.Review.append(entry).created, false);
  assert.equal(sheet.getLastRow(), 4);
  assert.equal(JSON.stringify(sheet.values).includes("1234567890123456"), false);
});

test("review records keep complete transaction details and reject oversized cells", () => {
  const context = makeContext();
  const sheet = seededStatusSheet(context);
  context.BT.Util.requireDevSpreadsheet = () => new Spreadsheet([sheet]);
  const memo = `receipt ABCD1234EFGH5678 ${"detail ".repeat(100)}`;
  const sourceFile = `Receipt-${"9".repeat(180)}.csv`;
  assert.equal(context.BT.Review.append({ ledger: "Alpha", reason: "IDENTITY_CONFLICT", sourceFile,
    existingValues: { "Account Number": "1234567890123456", "Receipt ID": "123456789012", Memo: memo },
    incomingValues: { Memo: "routing: 123456789; transaction 123456789012", Password: "secret" } }).created, true);
  const reviewStart = context.BT.Reporting.tableColumns.review - 1;
  const reviewRow = sheet.values[3];
  assert.match(reviewRow[reviewStart + context.BT.Tables.reviewHeaders.indexOf("Source File")], new RegExp(sourceFile));
  const evidence = {
    existing: JSON.parse(reviewRow[reviewStart + context.BT.Tables.reviewHeaders.indexOf("Existing Values")]),
    incoming: JSON.parse(reviewRow[reviewStart + context.BT.Tables.reviewHeaders.indexOf("Incoming Values")])
  };
  assert.equal(evidence.existing.Memo, memo);
  assert.equal(evidence.existing["Receipt ID"], "123456789012");
  assert.equal(evidence.existing["Account Number"], undefined);
  assert.equal(evidence.incoming.Memo, "routing: [redacted]; transaction 123456789012");
  assert.equal(evidence.incoming.Password, undefined);
  assert.throws(() => context.BT.Review.append({ ledger: "Alpha", reason: "IDENTITY_CONFLICT",
    existingValues: { Memo: "x".repeat(50001) } }), /REVIEW_VALUE_TOO_LONG/);
  assert.equal(sheet.getLastRow(), 4);
});

test("dashboard labels purpose, partial outcome, next action, and history", () => {
  const context = makeContext();
  const status = seededStatusSheet(context);
  context.BT.Util.requireDevSpreadsheet = () => new Spreadsheet([status]);
  context.BT.Reporting.show("Health Repair", [{ item: "Alpha", status: "REPAIRED" }, { item: "Alpha / conflict", status: "ERROR" }]);
  assert.equal(status.values[0][0], "Budget Tracker — DEV");
  assert.equal(status.values[1][2], "PARTIAL");
  assert.match(status.values[2][1], /reported errors/);
  assert.equal(status.values[3][context.BT.Reporting.tableColumns.history - 1], "2026-09-14T12:00:00Z");
  assert.equal(status.boldCells.get("1,1"), "bold");
  for (const label of ["Recovery", "Folders", "Ledger freshness", "Latest details"]) {
    const index = status.values.findIndex((row) => row[0] === label);
    assert.ok(status.values[index - 1].slice(0, 5).every((value) => value === ""));
    assert.ok(status.values[index - 2].slice(0, 5).every((value) => value === ""));
  }
  assert.equal(status.values[0][context.BT.Reporting.tableColumns.review - 1], "Import review cases");
  assert.ok(status.values.some((row) => row[0] === "Tables" && row[2] === "Review N:Z" && row[3] === "Audit log AB:AM (hidden)"));
  assert.equal(status.values[2][context.BT.Reporting.tableColumns.review - 1], "Case Key");
});

test("the report states what the backup proves and warns, without failing, when old backups were not pruned", () => {
  const context = makeContext();
  const status = seededStatusSheet(context);
  context.BT.Util.requireDevSpreadsheet = () => new Spreadsheet([status]);
  context.BT.Reporting.show("Import Results", [{ item: "Alpha", status: "SUCCESS" }], { backup: { id: "backup-id", name: "pre-change backup", retentionSkipped: false } });
  const recovery = status.values.find((row) => row[0] === "Recovery");
  assert.equal(recovery[1], "Pre-change backup created");
  assert.equal(status.values.some((row) => row[0] === "Backup retention"), false);

  context.BT.Reporting.show("Import Results", [{ item: "Alpha", status: "SUCCESS" }], { backup: { id: "backup-id", name: "pre-change backup", retentionSkipped: true } });
  const index = status.values.findIndex((row) => row[0] === "Recovery");
  assert.deepEqual(status.values[index + 1].slice(0, 3), ["Backup retention", "WARNING", "The new backup exists; pruning older backups was skipped."]);
  assert.equal(status.values[1][2], "PASS", "a skipped prune does not fail the operation");
  const folders = status.values.findIndex((row) => row[0] === "Folders");
  assert.ok(status.values[folders - 1].slice(0, 5).every((value) => value === "") && status.values[folders - 2].slice(0, 5).every((value) => value === ""));
});

test("project history, review, and log tables migrate into spaced native-table ranges without loss", () => {
  const context = makeContext();
  const status = new Sheet(context.BT.Config.statusSheet, [["Dashboard", "keep"]]);
  const historyRows = [["Time", "Action", "Outcome", "Summary", "Next Action", "Backup"], ["time", "Setup", "PASS", "one", "next", "backup"]];
  const reviewRows = [["Case Key", "Detected At", "Ledger", "Source Format", "Reason", "Existing Row", "Source File", "Source Row", "Existing Values", "Incoming Values", "Identity Basis", "Next Action", "State"],
    ["key", "time", "Alpha", "historical", "linked", 2, "", 3, "existing", "incoming", "id", "inspect", "OPEN"]];
  const logRows = [Array.from(context.BT.Setup.logHeaders), ["time", "IMPORT", "file", "hash", "alpha", "alpha", "Alpha", 1, 0, 0, "SUCCESS", ""]];
  const spreadsheet = new Spreadsheet([status, new Sheet(context.BT.Config.historySheet, historyRows),
    new Sheet(context.BT.Config.reviewSheet, reviewRows), new Sheet(context.BT.Config.logSheet, logRows)]);
  const migrated = context.BT.Setup.migrateProjectTables(spreadsheet, status);
  assert.deepEqual(JSON.parse(JSON.stringify(migrated)), { history: 1, review: 1, log: 1 });
  assert.equal(spreadsheet.getSheets().length, 1);
  assert.deepEqual(status.values[0].slice(0, 2), ["Dashboard", "keep"]);
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.values(spreadsheet, "history"))), historyRows);
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Tables.values(spreadsheet, "log"))), logRows);
  const reviewValues = context.BT.Tables.values(spreadsheet, "review");
  assert.deepEqual(reviewValues[0], Array.from(context.BT.Tables.reviewHeaders));
  assert.equal(reviewValues[1][context.BT.Tables.reviewHeaders.indexOf("State")], "OPEN");
  assert.deepEqual(JSON.parse(JSON.stringify(context.BT.Setup.migrateProjectTables(spreadsheet, status))), { history: 1, review: 1, log: 1 });
});

test("report consolidation expands only the DEV status sheet to fit the log table", () => {
  const context = makeContext();
  const sheet = new Sheet(context.BT.Config.statusSheet, [["Dashboard"]]);
  assert.equal(context.BT.Setup.ensureReportColumns(sheet), 39, "audit log ends at column AM");
  assert.equal(sheet.getMaxColumns(), 39);
  assert.equal(context.BT.Setup.ensureReportColumns(sheet), 39);
  assert.equal(sheet.getMaxColumns(), 39);
});

test("native Sheets tables are created from structural headers and appended by explicit sheet and range", () => {
  const statusHolder = {};
  let nativeTable = null;
  const requests = [];
  const Sheets = { Spreadsheets: {
    get: () => ({ sheets: [{ properties: { sheetId: statusHolder.status.getSheetId(), title: statusHolder.status.getName() }, tables: nativeTable ? [JSON.parse(JSON.stringify(nativeTable))] : [] }] }),
    batchUpdate: (body) => {
      requests.push(...body.requests);
      const added = body.requests.find((request) => request.addTable);
      if (added) nativeTable = { ...added.addTable.table, tableId: "history-table" };
      const updated = body.requests.find((request) => request.updateTable);
      if (updated) nativeTable.range = { ...updated.updateTable.table.range };
    }
  } };
  const context = makeContext({ Sheets });
  const status = seededStatusSheet(context);
  statusHolder.status = status;
  const spreadsheet = new Spreadsheet([status]);
  const ensured = context.BT.Tables.ensure(spreadsheet, "history");
  assert.equal(ensured.tableId, "history-table");
  const row = ["time", "Setup", "PASS", "one", "next", "backup"];
  assert.equal(context.BT.Tables.append(spreadsheet, "history", [row]), 1);
  assert.equal(requests[0].addTable.table.name, "Action history");
  // An empty table is created over its header plus one blank body row, by name and range only.
  assert.deepEqual(JSON.parse(JSON.stringify(requests[0].addTable.table)), { name: "Action history",
    range: { sheetId: status.getSheetId(), startRowIndex: 2, endRowIndex: 4, startColumnIndex: 6, endColumnIndex: 12 } });
  assert.equal(requests.some((request) => request.appendCells), false, "never appended by table ID alone");
  // The first row fills that blank body row; the table does not need to grow.
  assert.equal(requests.some((request) => request.updateTable), false);
  assert.deepEqual(JSON.parse(JSON.stringify(requests[1].updateCells.range)), { sheetId: status.getSheetId(), startRowIndex: 3, endRowIndex: 4, startColumnIndex: 6, endColumnIndex: 12 });
  assert.equal(requests[1].updateCells.rows[0].values[1].userEnteredValue.stringValue, "Setup");
  assert.equal(context.BT.Tables.updateBodyRows(spreadsheet, "history", [
    { index: 0, values: row }, { index: 1, values: ["later", "Audit", "PASS", "two", "next", ""] }
  ]), 2);
  assert.equal(requests[2].updateCells.range.startRowIndex, 3);
  assert.equal(requests[3].updateCells.range.startRowIndex, 4);

  // A table that is no longer where its definition says is never written.
  const resolved = context.BT.Tables.get(spreadsheet, "history");
  context.BT.Tables.get = () => ({ ...resolved, range: { ...resolved.range, sheetId: status.getSheetId() + 1000 } });
  const sent = requests.length;
  assert.throws(() => context.BT.Tables.append(spreadsheet, "history", [row]), /PROJECT_TABLE_TARGET_MISMATCH: Action history/);
  assert.equal(requests.length, sent);
});

test("native ledger tables are adopted by position, regardless of table or column names", () => {
  const context = makeContext();
  const headers = context.BT.Schema.businessHeadersForAccount("alpha").concat(context.BT.Schema.auditFields);
  const ledger = new Sheet("Alpha", [["Alpha"], headers]);
  const spreadsheet = new Spreadsheet([ledger]);
  const table = {
    tableId: "alpha-table", name: "Table1",
    range: { sheetId: ledger.getSheetId(), startRowIndex: 1, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: headers.length },
    columnProperties: headers.map((header, index) => ({ columnIndex: index, columnName: header }))
  };
  context.BT.Tables.metadata = () => ({ sheets: [{ properties: { sheetId: ledger.getSheetId(), title: ledger.getName() }, tables: [table] }] });
  assert.equal(context.BT.Tables.ledgerRegion(spreadsheet, ledger, 2, "alpha").table.tableId, "alpha-table");
  table.columnProperties[0].columnName = "Wrong";
  assert.equal(context.BT.Tables.ledgerRegion(spreadsheet, ledger, 2, "alpha").table.tableId, "alpha-table");
  table.range.startRowIndex = 0;
  const missing = context.BT.Tables.ledgerRegion(spreadsheet, ledger, 2, "alpha");
  assert.equal(missing.table, null);
  assert.equal(missing.issue, "NATIVE_TABLE_REQUIRED");
});

test("native ledger tables are ambiguous only when more than one table claims the header cell", () => {
  const context = makeContext();
  const headers = context.BT.Schema.businessHeadersForAccount("alpha").concat(context.BT.Schema.auditFields);
  const ledger = new Sheet("Alpha", [["Alpha"], headers]);
  const spreadsheet = new Spreadsheet([ledger]);
  const range = { sheetId: ledger.getSheetId(), startRowIndex: 1, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: headers.length };
  const columnProperties = headers.map((header, index) => ({ columnIndex: index, columnName: header }));
  const tables = [
    { tableId: "first", name: "Table1", range, columnProperties },
    { tableId: "second", name: "Table2", range, columnProperties }
  ];
  context.BT.Tables.metadata = () => ({ sheets: [{ properties: { sheetId: ledger.getSheetId(), title: ledger.getName() }, tables }] });
  assert.throws(() => context.BT.Tables.ledgerRegion(spreadsheet, ledger, 2, "alpha"), /AMBIGUOUS_LEDGER_TABLE/);
});

test("Setup backs up once and preserves titled ledgers and three project sheets", () => {
  const context = makeContext({ DriveApp: { getFileById: () => ({ getParents: () => ({ hasNext: () => true, next: () => ({}) }) }) } });
  const config = seededConfigSheet(context);
  const status = new Sheet(context.BT.Config.statusSheet, [["Dashboard"]]);
  const history = new Sheet(context.BT.Config.historySheet, [["Time", "Action", "Outcome", "Summary", "Next Action", "Backup"], ["time", "Setup", "PASS", "one", "next", "backup"]]);
  const review = new Sheet(context.BT.Config.reviewSheet, [["Case Key", "Detected At", "Ledger", "Source Format", "Reason", "Existing Row", "Source File", "Source Row", "Existing Values", "Incoming Values", "Identity Basis", "Next Action", "State"]]);
  const log = new Sheet(context.BT.Config.logSheet, [Array.from(context.BT.Setup.logHeaders), ["time", "IMPORT", "file", "hash", "alpha", "alpha", "Alpha", 1, 0, 0, "SUCCESS", ""]]);
  const ledgerSheets = context.BT.SourceRegistry.ledgerSheetNames().map((name) => {
    const adapter = context.BT.SourceRegistry.all().find((item) => item.destinationTab === name);
    return new Sheet(name, [context.BT.Schema.headersFor(adapter)]);
  });
  const spreadsheet = new Spreadsheet([status, history, review, log, config, ...ledgerSheets]);
  context.BT.Util.requireDevSpreadsheet = () => spreadsheet;
  context.BT.Util.withDocumentLock = (callback) => callback();
  context.BT.Setup.verifyWorkbook = () => true;
  context.BT.Setup.getOrCreateFolder = () => ({});
  let backups = 0;
  context.BT.Backup.create = () => { backups += 1; return { name: "pre-change backup", id: "backup" }; };
  assert.equal(context.BT.Setup.run().status, "READY");
  assert.equal(backups, 1);
  assert.deepEqual(spreadsheet.getSheets().map((sheet) => sheet.getName()), [context.BT.Config.statusSheet, context.BT.Config.configSheet, ...context.BT.SourceRegistry.ledgerSheetNames(), context.BT.Config.duplicateSheet]);
  assert.equal(ledgerSheets[0].values[1][0], "Posted Date");
  assert.equal(context.BT.Reporting.successfulFileHashes().hash, true);
  assert.equal(status.values[0][context.BT.Reporting.tableColumns.history - 1], "Action history");
  assert.equal(status.values[1][context.BT.Reporting.tableColumns.history - 1], "");
  assert.equal(status.values[2][context.BT.Reporting.tableColumns.history - 1], "Time");
  assert.equal(status.values[3][context.BT.Reporting.tableColumns.history - 1], "time");
  assert.equal(context.BT.Setup.run().status, "READY");
  assert.equal(backups, 1);
  assert.deepEqual(spreadsheet.getSheets().map((sheet) => sheet.getName()), [context.BT.Config.statusSheet, context.BT.Config.configSheet, ...context.BT.SourceRegistry.ledgerSheetNames(), context.BT.Config.duplicateSheet]);
});

test("DEV Setup uses the shared installation engine without rebinding", () => {
  const context = makeContext();
  context.BT.Util.getScriptProperties().setProperty(context.BT.Config.environmentProperty, context.BT.Config.expectedEnvironment);
  let options;
  context.BT.ProductionSetup.apply = (received) => {
    options = received;
    return { status: "READY" };
  };
  assert.equal(context.BT.Setup.run().status, "READY");
  assert.deepEqual(JSON.parse(JSON.stringify(options)), { bindInstallation: false });
});

test("consolidated import log still supplies successful content hashes", () => {
  const context = makeContext();
  const status = seededStatusSheet(context);
  context.BT.Util.requireDevSpreadsheet = () => new Spreadsheet([status]);
  context.BT.Reporting.appendLog({ operation: "IMPORT", fileHash: "content-hash", status: "SUCCESS", newCount: 1 });
  assert.equal(context.BT.Reporting.successfulFileHashes()["content-hash"], true);
  assert.equal(status.values[0][0], "Dashboard");
  assert.equal(status.values[3][context.BT.Reporting.tableColumns.log - 1], "2026-09-14T12:00:00Z");
});

test("all unresolved persistent review cases count as open", () => {
  const context = makeContext();
  const headers = Array.from(context.BT.Tables.reviewHeaders);
  const state = headers.indexOf("State");
  const old = Array(headers.length).fill(""); old[0] = "old"; old[3] = "Workbook Health"; old[state] = "OPEN";
  const current = Array(headers.length).fill(""); current[0] = "new"; current[3] = "Import Analysis"; current[state] = "OPEN";
  const status = seededStatusSheet(context, { review: [old, current] });
  context.BT.Util.requireDevSpreadsheet = () => new Spreadsheet([status]);
  assert.equal(context.BT.Review.openCount(), 2);
});

test("legacy DEV routing configuration migrates without ambiguous Wallet evidence", () => {
  const context = makeContext();
  const rows = [["Adapter", "Target Sheet", "Account Alias", "Last Four", "Filename Evidence", "Enabled"]];
  context.BT.SourceRegistry.all().forEach((format) => {
    rows.push([format.sourceFormatId, format.destinationTab, "", "", format.sourceFormatId === "wallet_4" ? "wallet|-transactions" : "", true]);
  });
  const sheet = new Sheet(context.BT.Config.configSheet, rows);
  assert.ok(context.BT.Setup.migrateLegacyConfig(sheet) > rows.length);
  const config = context.BT.Setup.validateConfig(sheet);
  assert.ok(config.rules.some((rule) => rule.sourceFormatId === "wallet_4" && rule.evidenceValue === "-transactions"));
  assert.equal(config.rules.some((rule) => rule.sourceFormatId === "wallet_4" && rule.evidenceValue === "wallet"), false);
});

test("legacy DEV log migration preserves file outcomes and is idempotent", () => {
  const context = makeContext();
  const oldHeaders = context.BT.Setup.legacyLogHeaders.slice();
  const oldRow = ["2026-09-16T00:00:00Z", "IMPORT", "file-id", "hash", "wallet_4", "Wallet CC", 0, 0, 1, "REJECTED", "IDENTITY_CONFLICT"];
  const sheet = new Sheet(context.BT.Config.logSheet, [oldHeaders, oldRow]);
  assert.equal(context.BT.Setup.isLegacyLog(sheet), true);
  assert.equal(context.BT.Setup.migrateLegacyLog(sheet), 1);
  assert.equal(context.BT.Setup.isLegacyLog(sheet), false);
  assert.deepEqual(JSON.parse(JSON.stringify(sheet.values[0])), Array.from(context.BT.Setup.logHeaders));
  assert.deepEqual(JSON.parse(JSON.stringify(sheet.values[1])), [
    oldRow[0], oldRow[1], oldRow[2], oldRow[3], "wallet", "wallet_4", "Wallet CC",
    oldRow[6], oldRow[7], oldRow[8], oldRow[9], oldRow[10]
  ]);
  assert.throws(() => context.BT.Setup.migrateLegacyLog(sheet), /LEGACY_LOG_REVIEW_REQUIRED/);
});

test("backup create failure blocks import before any ledger write", () => {
  const context = stubbedImport(["alpha"]);
  context.BT.Backup.create = () => { throw new Error("BACKUP_CREATE_FAILED"); };
  context.BT.LedgerWriter.append = () => assert.fail("ledger write must not occur without a pre-change backup");
  assert.throws(() => context.BT.ImportController.importApproved(true), /BACKUP_CREATE_FAILED/);
});

test("duplicate-table schema failure blocks import before any ledger write", () => {
  const context = stubbedImport(["alpha"], { keptOverlaps: [{ sourceRow: 2, existingRow: 5, differences: {} }] });
  context.BT.DuplicateLedger.ensure = () => { throw new Error("DUPLICATE_TABLE_SCHEMA_MISMATCH"); };
  context.BT.LedgerWriter.append = () => assert.fail("ledger write must not occur with an invalid duplicate table");
  assert.throws(() => context.BT.ImportController.importApproved(true), /DUPLICATE_TABLE_SCHEMA_MISMATCH/);
});
