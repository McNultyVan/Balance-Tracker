import assert from "node:assert/strict";
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import test from "node:test";
import { loadAppsScript } from "./load-apps-script.mjs";

function context() {
  return loadAppsScript({
    Utilities: {
      DigestAlgorithm: { SHA_256: "SHA_256" },
      Charset: { UTF_8: "UTF_8" },
      computeDigest: (_algorithm, value) => [...crypto.createHash("sha256").update(value).digest()].map((v) => v > 127 ? v - 256 : v),
      formatDate: (date) => date.toISOString().slice(0, 10)
    }
  });
}

test("CSV analysis parses each file once and table() matches tableFromRows()", () => {
  const bt = context().BT;
  const parse = bt.CsvParser.parse;
  let parses = 0;
  bt.CsvParser.parse = (text) => { parses += 1; return parse(text); };
  for (const file of fs.readdirSync("tests/fixtures").filter((name) => name.endsWith(".csv"))) {
    const text = fs.readFileSync(path.join("tests/fixtures", file), "utf8");
    parses = 0;
    let adapter;
    try {
      adapter = bt.Adapters.analyze(text, file, routingConfiguration(bt)).adapter;
    } catch (error) {
      assert.match(error.message, /AMBIGUOUS_SOURCE/, file);
      continue;
    }
    assert.equal(parses, 1, `${file} is parsed once`);
    assert.equal(JSON.stringify(bt.CsvParser.table(text, adapter.acceptedHeaders, adapter)),
      JSON.stringify(bt.CsvParser.tableFromRows(parse(text), adapter.acceptedHeaders, adapter)), file);
  }
});

test("text dates format without a Utilities call and the latest date is found without sorting", () => {
  const ctx = context();
  const bt = ctx.BT;
  assert.equal(bt.Adapters.parseDate(new Date(Date.UTC(2026, 0, 2))), "2026-01-02", "Date objects still use Utilities");
  ctx.Utilities.formatDate = () => assert.fail("text dates are formatted by padding");
  assert.equal(bt.Adapters.parseDate("5/1/26"), "2026-05-01");
  assert.equal(bt.Adapters.parseDate("2026-12-31"), "2026-12-31");
  assert.equal(bt.Adapters.parseDate("0999-01-01"), "0999-01-01");
  assert.throws(() => bt.Adapters.parseDate("02/30/2026"), /INVALID_DATE/);
  assert.equal(bt.Adapters.latestDate(["2026-01-02", null, "", "2026-11-30", "2026-02-28"]), "2026-11-30");
  assert.equal(bt.Adapters.latestDate([null, ""]), null);
  assert.equal(bt.Adapters.latestDate([]), null);
});

test("parsing with an approved adapter matches analysis without any routing search", () => {
  const bt = context().BT;
  const detect = bt.SourceRegistry.detect;
  for (const file of fs.readdirSync("tests/fixtures").filter((name) => name.endsWith(".csv"))) {
    const text = fs.readFileSync(path.join("tests/fixtures", file), "utf8");
    let analysis;
    try {
      analysis = bt.Adapters.analyze(text, file, routingConfiguration(bt));
    } catch {
      continue;
    }
    bt.SourceRegistry.detect = () => assert.fail("no routing during approved parsing");
    const parsed = bt.Adapters.parseWithAdapter(text, analysis.adapter);
    bt.SourceRegistry.detect = detect;
    assert.equal(parsed.adapter, analysis.adapter);
    assert.equal(JSON.stringify({ ...parsed, adapter: null }), JSON.stringify({ ...analysis, adapter: null }), file);
  }
  const alpha = bt.SourceRegistry.bySourceFormatId("alpha");
  assert.throws(() => bt.Adapters.parseWithAdapter("", alpha), /CSV is empty/);
  assert.throws(() => bt.Adapters.parseWithAdapter(["Other,Header", "1,2"].join(String.fromCharCode(10)), alpha), /supported header not found/);
});

test("detection samples rows from an offset without a copied tail", () => {
  const bt = context().BT;
  const headers = ["Date", "Transaction", "Name", "Memo", "Amount"];
  const configuration = { accounts: {}, sourceFormats: {}, rules: [
    { sourceFormatId: "delta_cc", evidenceType: "ACCOUNT_LAST4", evidenceValue: "11-1", enabled: true }
  ] };
  const rows = [["SAMPLE preamble"], headers, ["05/01/2026", "DEBIT", "SAMPLE", "TRANSFERRED FROM VS Z26-7111111-1", "-1"]];
  assert.equal(bt.SourceRegistry.detect(headers, "export.csv", configuration, true, rows, 2).sourceFormatId, "delta_cc");
  assert.throws(() => bt.SourceRegistry.detect(headers, "export.csv", configuration, true, rows, 3), /AMBIGUOUS_SOURCE/, "rows before the offset are not evidence");
});

function routingConfiguration(bt, extraRules = []) {
  const accounts = Object.fromEntries(bt.SourceRegistry.allAccounts().map((account) => [account.accountId, { enabled: true }]));
  const sourceFormats = Object.fromEntries(bt.SourceRegistry.all().map((format) => [format.sourceFormatId, { enabled: true }]));
  const rules = [...bt.SourceRegistry.defaultDetectionRules(), ...extraRules];
  return { accounts, sourceFormats, rules };
}

test("CSV parser handles BOM, quoted comma, newline, escaped quote, and trailing cell", () => {
  const bt = context().BT;
  const rows = bt.CsvParser.parse('\uFEFFA,B,C,D\r\n1,"two,parts","line1\nline2","a""b"\r\n2,3,4,');
  assert.deepEqual(JSON.parse(JSON.stringify(rows)), [
    ["A", "B", "C", "D"],
    ["1", "two,parts", "line1\nline2", 'a"b'],
    ["2", "3", "4", ""]
  ]);
});

test("malformed row width and duplicate headers fail closed", () => {
  const bt = context().BT;
  assert.throws(() => bt.CsvParser.table("A,B\n1", [["A", "B"]]), /row width/);
  assert.throws(() => bt.CsvParser.table("A,A\n1,2", [["A", "A"]]), /duplicate header/);
});

test("dates and financial numbers use strict syntax and real calendar dates", () => {
  const bt = context().BT;
  for (const value of ["2026-02-31", "02/29/2026", "13/01/2026", "2026/01/01"]) {
    assert.throws(() => bt.Adapters.parseDate(value), /INVALID_DATE/);
  }
  assert.equal(bt.Adapters.parseDate("2024-02-29"), "2024-02-29");
  assert.equal(bt.Adapters.parseNumber("-$1,234.567"), -1234.567);
  assert.equal(bt.Adapters.parseNumber("(€1,234.50)"), -1234.5);
  assert.equal(bt.Adapters.parseNumber("+12.3400"), 12.34);
  for (const value of ["1,23.00", "1,2345", "(1)-", "(-1)", "12%", "1e3", "--1", "1 000"] ) {
    assert.throws(() => bt.Adapters.parseNumber(value), /INVALID_NUMBER/);
  }
});

test("all fixture versions route and normalize without full account numbers", () => {
  const bt = context().BT;
  const routing = routingConfiguration(bt);
  const fixtures = JSON.parse(fs.readFileSync("tests/fixtures/metadata.json", "utf8"));
  for (const fixture of fixtures) {
    const text = fs.readFileSync(path.join("tests/fixtures", fixture.file), "utf8");
    const result = bt.Adapters.analyze(text, fixture.file, routing);
    assert.equal(result.adapter.sourceFormatId, fixture.sourceFormat);
    assert.equal(result.adapter.destinationTab, fixture.destinationTab);
    assert.equal(result.dataThrough, fixture.dataThrough);
    assert.ok(result.records.length > 0);
    assert.ok(!JSON.stringify(result.records).includes("1234567890123456"));
  }
});

test("shared five-column source without account evidence is ambiguous", () => {
  const bt = context().BT;
  assert.throws(() => bt.Adapters.analyze("Date,Transaction,Name,Memo,Amount\n01/01/2026,DEBIT,SAMPLE,,1.00", "export.csv"), /AMBIGUOUS_SOURCE/);
});

test("account last-four evidence can route a generic five-column filename", () => {
  const bt = context().BT;
  const routing = routingConfiguration(bt, [{ sourceFormatId: "northbank_checking", evidenceType: "ACCOUNT_LAST4", evidenceValue: "0000", enabled: true }]);
  const result = bt.Adapters.analyze("Date,Transaction,Name,Memo,Amount\n01/01/2026,DEBIT,SAMPLE,,1.00", "export-0000.csv", routing);
  assert.equal(result.adapter.sourceFormatId, "northbank_checking");
});

test("default last-four rules separate identical-header card exports by filename", () => {
  const bt = context().BT;
  const routing = routingConfiguration(bt);
  const text = "Date,Transaction,Name,Memo,Amount\n01/01/2026,DEBIT,SAMPLE,,1.00";
  assert.equal(bt.Adapters.analyze(text, "Credit Card - 0001_01-01-2026_02-01-2026.csv", routing).adapter.sourceFormatId, "delta_cc");
  assert.equal(bt.Adapters.analyze(text, "Credit Card - 0002_01-01-2026_02-01-2026.csv", routing).adapter.sourceFormatId, "northbank_shade");
  assert.throws(() => bt.Adapters.analyze(text, "Credit Card - 0003_01-01-2026_02-01-2026.csv", routing), /AMBIGUOUS_SOURCE/);
});

test("header evidence wins over misleading filename evidence", () => {
  const bt = context().BT;
  const routing = routingConfiguration(bt);
  const result = bt.Adapters.analyze(fs.readFileSync("tests/fixtures/alpha.csv", "utf8"), "grocer.csv", routing);
  assert.equal(result.adapter.sourceFormatId, "alpha");
});

test("header evidence after a preamble still wins over misleading filename evidence", () => {
  const bt = context().BT;
  const routing = routingConfiguration(bt);
  const text = `Export generated\n${fs.readFileSync("tests/fixtures/alpha.csv", "utf8")}`;
  const result = bt.Adapters.analyze(text, "grocer.csv", routing);
  assert.equal(result.adapter.sourceFormatId, "alpha");
});

test("filename rules are fallback after last-four evidence", () => {
  const bt = context().BT;
  const rules = [
    { sourceFormatId: "northbank_checking", evidenceType: "ACCOUNT_LAST4", evidenceValue: "0000", enabled: true },
    { sourceFormatId: "northbank_grocer", evidenceType: "FILENAME_CONTAINS", evidenceValue: "grocer", enabled: true }
  ];
  const routing = routingConfiguration(bt, rules);
  const text = "Date,Transaction,Name,Memo,Amount\n01/01/2026,DEBIT,SAMPLE,,1.00";
  assert.equal(bt.Adapters.analyze(text, "grocer-0000.csv", routing).adapter.sourceFormatId, "northbank_checking");
  assert.equal(bt.Adapters.analyze(text, "grocer.csv", routing).adapter.sourceFormatId, "northbank_grocer");
});

test("disabled accounts, formats, and rules do not route", () => {
  const bt = context().BT;
  const text = "Date,Transaction,Name,Memo,Amount\n01/01/2026,DEBIT,SAMPLE,,1.00";
  const routing = routingConfiguration(bt);
  routing.accounts.northbank_checking.enabled = false;
  assert.throws(() => bt.Adapters.analyze(text, "checking.csv", routing), /AMBIGUOUS_SOURCE/);
  routing.accounts.northbank_checking.enabled = true;
  routing.sourceFormats.northbank_checking.enabled = false;
  assert.throws(() => bt.Adapters.analyze(text, "checking.csv", routing), /AMBIGUOUS_SOURCE/);
  routing.sourceFormats.northbank_checking.enabled = true;
  routing.rules = routing.rules.map((rule) => rule.sourceFormatId === "northbank_checking" ? { ...rule, enabled: false } : rule);
  assert.throws(() => bt.Adapters.analyze(text, "checking.csv", routing), /AMBIGUOUS_SOURCE/);
});

test("Wallet formats share one logical account and destination", () => {
  const bt = context().BT;
  for (const sourceFormatId of ["wallet_4", "wallet_15"]) {
    const format = bt.SourceRegistry.bySourceFormatId(sourceFormatId);
    assert.equal(format.accountId, "wallet");
    assert.equal(format.destinationWorkbook, "Sample Workbook");
    assert.equal(format.destinationTab, "Wallet CC");
  }
});

test("identity hashes retain the prior source-format and destination basis", () => {
  const bt = context().BT;
  const format = bt.SourceRegistry.bySourceFormatId("alpha");
  const fields = { posted_date: "2026-01-01", reference_id: "REF-001", payee: "SAMPLE", address: "", amount: -10 };
  const selected = { reference_id: "REF-001" };
  assert.equal(bt.Identity.fingerprint(format, fields, ["reference_id"]), bt.Identity.hash(bt.Identity.stableStringify({ adapter: "alpha", target: "Alpha", fields: selected })));
});

test("Wallet identity hashes retain their distinct source-format bases", () => {
  const bt = context().BT;
  const cases = [
    ["wallet_4", { transaction_id: "EVENT-1" }, ["transaction_id"]],
    ["wallet_15", { transaction_id: "EVENT-1", status: "Completed", transaction_type: "Payment", time: "12:00:00" }, ["transaction_id", "status", "transaction_type", "time"]]
  ];
  for (const [sourceFormatId, fields, keys] of cases) {
    const format = bt.SourceRegistry.bySourceFormatId(sourceFormatId);
    const selected = Object.fromEntries(keys.map((key) => [key, bt.Identity.normalizeText(fields[key])]));
    const expected = bt.Identity.hash(bt.Identity.stableStringify({ adapter: sourceFormatId, target: "Wallet CC", fields: selected }));
    assert.equal(bt.Identity.fingerprint(format, fields, keys), expected);
  }
});

test("Delta semantics retain distinct type/date fields and only last four", () => {
  const bt = context().BT;
  const text = fs.readFileSync("tests/fixtures/delta.csv", "utf8");
  const record = bt.Adapters.analyze(text, "delta.csv").records[0];
  assert.equal(record.fields.asset_type, "Cash");
  assert.equal(record.fields.transaction_date, "2026-04-01");
  assert.equal(record.fields.settlement_date, "2026-04-03");
  assert.equal(record.fields.account_last4, "3456");
  assert.equal(record.fields.price, 10);
  assert.equal(record.fields.quantity, 1);
  assert.deepEqual([...bt.Adapters.analyze(text, "delta.csv").diagnostics], ["IGNORED_NON_TABULAR_TRAILER"]);
});

test("source extra columns are diagnosed when empty and rejected when nonempty", () => {
  const bt = context().BT;
  const header = "Posted Date,Reference Number,Payee,Address,Amount,Extra";
  const empty = bt.Adapters.analyze(`${header}\n01/16/2026,REF-1,SAMPLE,,12.00,`, "alpha.csv");
  assert.deepEqual([...empty.diagnostics], ["EMPTY_EXTRA_COLUMN"]);
  assert.throws(() => bt.Adapters.analyze(`${header}\n01/16/2026,REF-1,SAMPLE,,12.00,value`, "alpha.csv"), /UNKNOWN_NONEMPTY_COLUMN/);
});

test("Delta trailer policy rejects a truncated tabular row", () => {
  const bt = context().BT;
  const header = "Run Date,Account,Account Number,Action,Symbol,Description,Type,Price ($),Quantity,Commission ($),Fees ($),Accrued Interest ($),Amount ($),Settlement Date";
  assert.throws(() => bt.Adapters.analyze(`${header}\n04/01/2026,SAMPLE,1234567890123456,BUY,SAMP,FUND,Cash,10,1,0,0,0,-10,04/03/2026\n04/04/2026`, "delta.csv"), /row width/);
});

test("medium identity uses only the validated token while payload retains memo", () => {
  const bt = context().BT;
  const adapter = bt.SourceRegistry.bySourceFormatId("delta_cc");
  const firstFields = { transaction_date: "2026-01-01", transaction_type: "Sale", description: "SAMPLE", memo: "12345678901234567890123; 05411; original", amount: -1 };
  const changedFields = { ...firstFields, memo: "12345678901234567890123; 05411; changed" };
  const first = bt.Identity.decorate(adapter, firstFields, 1);
  const changed = bt.Identity.decorate(adapter, changedFields, 1);
  assert.equal(first.identityBasis, "memo_token");
  assert.equal(first.recordId, changed.recordId);
  assert.notEqual(first.payloadHash, changed.payloadHash);
  assert.equal(bt.Identity.reconcile([{ ...changed, fields: changedFields }], [{ ...first, fields: firstFields }])[0].status, "KEPT_OVERLAP");
});

test("medium identity compares the token its configured pattern matched", () => {
  const bt = context().BT;
  const adapter = Object.assign({}, bt.SourceRegistry.bySourceFormatId("delta_cc"), { mediumIdPattern: "REF-\\d{6}" });
  const row = (memo, amount = -1) => {
    const fields = { transaction_date: "2026-01-01", transaction_type: "Sale", description: "SAMPLE", memo, amount };
    return Object.assign({ fields }, bt.Identity.decorate(adapter, fields, 1));
  };
  const existing = row("PAID REF-123456 original");
  assert.equal(existing.identityBasis, "memo_token");
  assert.equal(existing.identityToken, "REF-123456");
  assert.equal(bt.Identity.reconcile([row("PAID REF-123456 original")], [existing])[0].status, "DUPLICATE", "same token and fields");
  assert.equal(bt.Identity.reconcile([row("PAID REF-123456 changed", -2)], [existing])[0].status, "KEPT_OVERLAP", "same token, differing fields");
  assert.equal(bt.Identity.reconcile([row("PAID REF-654321 original")], [existing])[0].status, "NEW", "different token");
});

// A scan-every-known-row statement of the reconciliation rules, kept as the reference the indexed
// one must match: exact matches first; weak rows one-for-one by occurrence; a strong or medium
// identifier yields a kept overlap only while it names one distinct transaction, and otherwise falls
// back to occurrence-aware weak identity.
function linearReconcile(bt, incoming, existing) {
  const known = existing.slice();
  const usedIds = {};
  const same = (row, item) => item.fields && row.fields ? Object.keys(bt.Identity.differences(row, item)).length === 0 : item.payloadHash === row.payloadHash;
  known.forEach((row) => { if (row.recordId) usedIds[row.recordId] = true; });
  const classify = (row) => {
    if (!row.fields) {
      const matches = known.filter((item) => item.recordId === row.recordId);
      const exact = matches.find((item) => same(row, item));
      return exact ? { status: "DUPLICATE", existing: exact } : { status: matches.length ? "KEPT_OVERLAP" : "NEW", existing: matches[0] };
    }
    const identified = known.filter((item) => item.fields && bt.Identity.sameIdentifier(row, item));
    const legacy = known.filter((item) => !item.fields && item.recordId === row.recordId);
    if (row.identityConfidence === "WEAK") {
      const occurrence = row.identityOccurrence || 1;
      const exact = identified.filter((item) => same(row, item))[occurrence - 1] || legacy.find((item) => same(row, item));
      if (exact) return { status: "DUPLICATE", existing: exact };
      const changed = identified.length >= occurrence ? identified.find((item) => !same(row, item)) : legacy[0];
      return { status: changed ? "KEPT_OVERLAP" : "NEW", existing: changed };
    }
    const candidates = known.filter((item) => identified.includes(item) || legacy.includes(item));
    const exact = candidates.find((item) => same(row, item));
    if (exact) return { status: "DUPLICATE", existing: exact };
    const distinct = [];
    identified.forEach((item) => { if (!distinct.some((other) => same(item, other))) distinct.push(item); });
    if (distinct.length > 1) {
      linearReconcile.ambiguous += 1;
      const weak = bt.Identity.weakKey(row);
      const occurrence = row.weakOccurrence || 1;
      const weakExact = weak === null ? undefined : known.filter((item) => item.fields && bt.Identity.weakKey(item) === weak && same(row, item))[occurrence - 1];
      return weakExact ? { status: "DUPLICATE", existing: weakExact } : { status: "NEW" };
    }
    return { status: candidates.length ? "KEPT_OVERLAP" : "NEW", existing: candidates[0] };
  };
  return incoming.map((row) => {
    const matched = classify(row);
    if (matched.status === "DUPLICATE") return { status: "DUPLICATE", row, existing: matched.existing };
    const prior = matched.existing;
    if (usedIds[row.recordId]) row.recordId = bt.Identity.hash(`${row.recordId}:${row.payloadHash}`);
    if (usedIds[row.recordId]) throw new Error("DUPLICATE_RECORD_ID_COLLISION");
    usedIds[row.recordId] = true;
    known.push(row);
    return { status: matched.status, row, existing: prior, differences: prior ? bt.Identity.differences(row, prior) : null };
  });
}

function reconciliationCase(bt, seed) {
  let state = seed;
  const random = (count) => { state = (state * 1103515245 + 12345) % 2147483648; return state % count; };
  const pick = (values) => values[random(values.length)];
  const adapters = ["alpha", "beta_skyline", "delta_cc"].map((id) => bt.SourceRegistry.bySourceFormatId(id));
  const row = (tag) => {
    const adapter = pick(adapters);
    const fields = {
      posted_date: pick(["2026-01-01", "01/01/2026", "2026-01-02"]), transaction_date: pick(["2026-01-01", "2026-01-02"]),
      reference_id: pick(["REF-1", "ref 1", "REF-2", "", "   "]), payee: "SAMPLE", address: "", description: pick(["SAMPLE", "sample", "OTHER"]),
      amount: pick([-1, -1, "-1.00", -2]), transaction_type: "Sale", category: "", posted: "",
      memo: pick(["11111111111111111111111; 05411; ;", "22222222222222222222222; 05411; ;", "; ; 1234SAMPLEHOLDER; ;", ""])
    };
    const decorated = Object.assign({ tag, fields }, bt.Identity.decorate(adapter, fields, 1 + random(2)));
    const shape = random(6);
    if (shape === 0) return { tag, recordId: decorated.recordId, payloadHash: decorated.payloadHash, identityConfidence: decorated.identityConfidence };
    if (shape === 1) { delete decorated.identityKeys; }
    return decorated;
  };
  return {
    existing: Array.from({ length: 5 + random(20) }, (_, index) => row(`existing-${index}`)),
    incoming: Array.from({ length: 5 + random(20) }, (_, index) => row(`incoming-${index}`))
  };
}

function reconciliationOutcome(run, testCase) {
  const copy = JSON.parse(JSON.stringify(testCase));
  try {
    return JSON.stringify(run(copy.incoming, copy.existing).map((item) => [item.status, item.row.tag, item.row.recordId, item.existing ? item.existing.tag : null, item.differences || null]));
  } catch (error) {
    return error.message;
  }
}

test("indexed reconciliation classifies exactly as the linear scan does, across any file boundary", () => {
  const bt = context().BT;
  const statuses = new Set();
  linearReconcile.ambiguous = 0;
  for (let seed = 1; seed <= 300; seed += 1) {
    const testCase = reconciliationCase(bt, seed);
    const expected = reconciliationOutcome((incoming, existing) => linearReconcile(bt, incoming, existing), testCase);
    assert.equal(reconciliationOutcome((incoming, existing) => bt.Identity.reconcile(incoming, existing), testCase), expected, `seed ${seed}`);
    // The same rows split into two files reconciled against one evolving state classify identically.
    const split = (incoming, existing) => {
      const state = bt.Identity.state(existing);
      const middle = seed % incoming.length;
      return bt.Identity.reconcile(incoming.slice(0, middle), state).concat(bt.Identity.reconcile(incoming.slice(middle), state));
    };
    assert.equal(reconciliationOutcome(split, testCase), expected, `seed ${seed} split`);
    (expected.match(/"(NEW|DUPLICATE|KEPT_OVERLAP)"/g) || []).forEach((status) => statuses.add(status));
  }
  assert.deepEqual([...statuses].sort(), ['"DUPLICATE"', '"KEPT_OVERLAP"', '"NEW"'], "the generated cases cover every outcome");
  assert.ok(linearReconcile.ambiguous > 0, "the generated cases include ambiguous identifiers");
});

test("indexed reconciliation looks up candidates instead of scanning every historical row", () => {
  const bt = context().BT;
  const adapter = bt.SourceRegistry.bySourceFormatId("alpha");
  const row = (index, amount) => {
    const fields = { posted_date: "2026-01-01", reference_id: `REF-${index}`, payee: "SAMPLE", address: "", amount };
    return Object.assign({ fields }, bt.Identity.decorate(adapter, fields, 1));
  };
  const existing = Array.from({ length: 400 }, (_, index) => row(index, -1));
  const incoming = Array.from({ length: 100 }, (_, index) => row(index * 7, index % 2 ? -1 : -3));
  const identityValue = bt.Identity.identityValue;
  const differences = bt.Identity.differences;
  let lookups = 0;
  let comparisons = 0;
  bt.Identity.identityValue = (...args) => { lookups += 1; return identityValue(...args); };
  bt.Identity.differences = (...args) => { comparisons += 1; return differences(...args); };
  const result = bt.Identity.reconcile(incoming, existing);
  assert.deepEqual([...new Set(result.map((item) => item.status))].sort(), ["DUPLICATE", "KEPT_OVERLAP", "NEW"]);
  assert.ok(lookups <= existing.length + incoming.length * 2, `identifier values computed ${lookups} times, not per pair`);
  assert.ok(comparisons <= incoming.length * 2, `field comparisons ${comparisons} are limited to real candidates`);
});

test("fixture signs, precision, Gamma net, and Beta category remain source-faithful", () => {
  const bt = context().BT;
  const beta = bt.Adapters.analyze(fs.readFileSync("tests/fixtures/beta.csv", "utf8"), "beta.csv").records;
  assert.ok(beta.some((record) => record.fields.amount < 0));
  assert.equal(beta[0].fields.category, "Travel");
  assert.equal(beta[1].fields.category, "");
  const gamma = bt.Adapters.analyze(fs.readFileSync("tests/fixtures/gamma.csv", "utf8"), "gamma.csv").records;
  const debit = gamma.reduce((sum, record) => sum + (record.fields.debit || 0), 0);
  const credit = gamma.reduce((sum, record) => sum + (record.fields.credit || 0), 0);
  assert.equal(debit, 86.97);
  assert.equal(credit, 200);
  assert.equal(credit - debit, 113.03);
});

// A decorated row of a registered source format, as parsing produces it.
function identityRow(bt, sourceFormatId, fields, occurrence = 1) {
  return Object.assign({ fields }, bt.Identity.decorate(bt.SourceRegistry.bySourceFormatId(sourceFormatId), fields, occurrence));
}

const statusesOf = (results) => results.map((item) => item.status);

test("weak identities reconcile one-for-one by occurrence", () => {
  const bt = context().BT;
  const fields = { transaction_date: "2026-01-01", posted_date: "2026-01-02", amount: -5, description: "SAMPLE", transaction_type: "Sale", memo: "", category: "Other" };
  const occurrence = (number) => identityRow(bt, "beta_skyline", { ...fields }, number);
  assert.notEqual(occurrence(1).recordId, occurrence(2).recordId);
  assert.deepEqual(statusesOf(bt.Identity.reconcile([occurrence(1), occurrence(2)], [occurrence(1)])), ["DUPLICATE", "NEW"],
    "an excess incoming occurrence is new");
  assert.deepEqual(statusesOf(bt.Identity.reconcile([occurrence(1), occurrence(2)], [occurrence(1), occurrence(2)])), ["DUPLICATE", "DUPLICATE"]);
  const state = bt.Identity.state([]);
  assert.deepEqual(statusesOf(bt.Identity.reconcile([occurrence(1), occurrence(2)], state)), ["NEW", "NEW"],
    "two identical transactions into an empty ledger are both kept");
  assert.deepEqual(statusesOf(bt.Identity.reconcile([occurrence(1), occurrence(2)], state)), ["DUPLICATE", "DUPLICATE"],
    "reimporting the same multiplicity writes nothing");
  assert.deepEqual(statusesOf(bt.Identity.reconcile([occurrence(1), occurrence(2), occurrence(3)], state)), ["DUPLICATE", "DUPLICATE", "NEW"]);
});

test("a weak occurrence whose other fields changed is a kept overlap", () => {
  const bt = context().BT;
  const fields = { status: "Pending", transaction_date: "2026-05-01", description: "SAMPLE STORE", debit: 86.97, credit: "", account_holder: "SAMPLE MEMBER" };
  const pending = identityRow(bt, "gamma_depot", fields);
  const cleared = identityRow(bt, "gamma_depot", { ...fields, status: "Cleared" });
  assert.equal(pending.identityConfidence, "WEAK");
  const [result] = bt.Identity.reconcile([cleared], [pending]);
  assert.equal(result.status, "KEPT_OVERLAP");
  assert.deepEqual(Object.keys(result.differences), ["status"]);
});

test("an identifier shared by distinct transactions is ambiguous and never picks a candidate", () => {
  const bt = context().BT;
  const row = (amount, payee = "SAMPLE") => identityRow(bt, "alpha", { posted_date: "2026-01-01", reference_id: "REF-1", payee, address: "", amount });
  const [unique] = bt.Identity.reconcile([row(-11)], [row(-10)]);
  assert.equal(unique.status, "KEPT_OVERLAP", "a unique strong identifier with a changed amount is a kept overlap");
  assert.equal(unique.existing.fields.amount, -10);
  const known = [row(-10), row(-20, "OTHER")];
  assert.equal(bt.Identity.reconcile([row(-10)], known)[0].status, "DUPLICATE", "an exact match wins over ambiguity");
  assert.equal(bt.Identity.reconcile([row(-20, "OTHER")], known)[0].status, "DUPLICATE");
  const [different] = bt.Identity.reconcile([row(-30)], known);
  assert.equal(different.status, "NEW", "an ambiguous identifier is never a kept overlap");
  assert.equal(different.existing, undefined);
  assert.notEqual(different.row.recordId, known[0].recordId, "the new row still receives a distinct Record ID");
});

test("an ambiguous identifier falls back to occurrence-aware weak identity", () => {
  const bt = context().BT;
  const row = (amount) => identityRow(bt, "alpha", { posted_date: "2026-01-01", reference_id: "REF-1", payee: "SAMPLE", address: "", amount });
  // A historical row from a ledger without the identifier column shares only the weak fields.
  const weakOnly = identityRow(bt, "alpha", { posted_date: "2026-01-01", payee: "SAMPLE", address: "", amount: -30 });
  delete weakOnly.fields.reference_id;
  const known = [row(-10), row(-20), weakOnly];
  assert.equal(bt.Identity.reconcile([row(-30)], known)[0].status, "DUPLICATE", "weak evidence proves the transaction exists");
  const second = identityRow(bt, "alpha", { posted_date: "2026-01-01", reference_id: "REF-1", payee: "SAMPLE", address: "", amount: -30 }, 2);
  assert.equal(bt.Identity.reconcile([second], known)[0].status, "NEW", "a second weak occurrence is not proved by one known row");
  assert.equal(bt.Identity.reconcile([row(-30)], [row(-10), weakOnly])[0].status, "KEPT_OVERLAP",
    "an unambiguous identifier keeps its kept-overlap behavior");
});

test("ambiguity introduced by an earlier incoming row or file applies to later ones", () => {
  const bt = context().BT;
  const row = (amount) => identityRow(bt, "alpha", { posted_date: "2026-01-01", reference_id: "REF-1", payee: "SAMPLE", address: "", amount });
  assert.deepEqual(statusesOf(bt.Identity.reconcile([row(-20), row(-30)], [row(-10)])), ["KEPT_OVERLAP", "NEW"],
    "the second distinct transaction makes the identifier ambiguous for the third");
  const state = bt.Identity.state([row(-10)]);
  assert.deepEqual(statusesOf(bt.Identity.reconcile([row(-20)], state)), ["KEPT_OVERLAP"]);
  assert.deepEqual(statusesOf(bt.Identity.reconcile([row(-30)], state)), ["NEW"], "a later file sees the ambiguity an earlier file introduced");
  assert.deepEqual(statusesOf(bt.Identity.reconcile([row(-10), row(-20), row(-30)], state)), ["DUPLICATE", "DUPLICATE", "DUPLICATE"]);
});

test("a repeated medium token naming distinct transactions becomes ambiguous", () => {
  const bt = context().BT;
  const token = "12345678901234567890123; 05411; ; ; ;";
  const row = (description, amount) => identityRow(bt, "northbank_checking", { transaction_date: "2026-03-02", transaction_type: "DEBIT", description, memo: token, amount });
  assert.equal(row("SAMPLE PURCHASE", -25).identityConfidence, "MEDIUM");
  const [changed] = bt.Identity.reconcile([row("SAMPLE PURCHASE UPDATED", -25)], [row("SAMPLE PURCHASE", -25)]);
  assert.equal(changed.status, "KEPT_OVERLAP", "a unique valid token with a changed description is a kept overlap");
  const known = [row("SAMPLE PURCHASE", -25), row("SAMPLE FEE", -3)];
  assert.deepEqual(statusesOf(bt.Identity.reconcile([row("SAMPLE PURCHASE", -25), row("SAMPLE FEE", -3)], known)), ["DUPLICATE", "DUPLICATE"]);
  assert.equal(bt.Identity.reconcile([row("SAMPLE REFUND", 3)], known)[0].status, "NEW");
});

test("the five-column medium identifier is only a leading 23-digit transaction token", () => {
  const bt = context().BT;
  const classify = (memo) => bt.Identity.classify(bt.SourceRegistry.bySourceFormatId("delta_cc"), { memo }).confidence;
  for (const memo of ["; ; ; 1234SAMPLEHOLDER; ; ;", "SAMPLETOWNSAMPLETOWN; 05411; ;", "Payment SMP1234567890", "ABCDEFGH1234567890; 05411; ; ; ;",
    "1234567890123; 05411;", "; 12345678901234567890123; ;", "123456789012345678901234; 05411;", "12345678901234567890123 no delimiter"]) {
    assert.equal(classify(memo), "WEAK", memo);
  }
  assert.equal(classify("12345678901234567890123; 05411; ; ; ;"), "MEDIUM");
  assert.equal(classify("  12345678901234567890123 ; 05411"), "MEDIUM");
  const repeated = (description, amount) => identityRow(bt, "delta_cc", { transaction_date: "2026-01-01", transaction_type: "DEBIT", description, memo: "; ; ; 1234SAMPLEHOLDER; ; ;", amount });
  assert.equal(bt.Identity.reconcile([repeated("SAMPLE FEE", -30)], [repeated("SAMPLE PURCHASE", -10)])[0].status, "NEW",
    "a repeated non-transaction memo value never links different transactions");
});

test("a file that cannot be reconciled leaves the known state unchanged", () => {
  const bt = context().BT;
  const row = (amount) => identityRow(bt, "alpha", { posted_date: "2026-01-01", reference_id: "REF-1", payee: "SAMPLE", address: "", amount });
  const other = identityRow(bt, "alpha", { posted_date: "2026-01-02", reference_id: "REF-2", payee: "SAMPLE", address: "", amount: -5 });
  const collision = row(-20);
  const state = bt.Identity.state([row(-10), { recordId: bt.Identity.hash(`${collision.recordId}:${collision.payloadHash}`), payloadHash: "other" }]);
  assert.throws(() => bt.Identity.reconcile([other, collision], state), /DUPLICATE_RECORD_ID_COLLISION/);
  assert.deepEqual(statusesOf(bt.Identity.reconcile([identityRow(bt, "alpha", { ...other.fields }), row(-30)], state)), ["NEW", "KEPT_OVERLAP"],
    "the failed file's accepted row and its ambiguity were rolled back");
});

test("same strong identity with changed payload keeps both rows", () => {
  const bt = context().BT;
  const adapter = bt.SourceRegistry.bySourceFormatId("alpha");
  const original = { posted_date: "2026-01-01", reference_id: "REF-001", payee: "SAMPLE", address: "", amount: -10 };
  const changed = { ...original, amount: -11 };
  const first = Object.assign({ fields: original }, bt.Identity.decorate(adapter, original, 1));
  const second = Object.assign({ fields: changed }, bt.Identity.decorate(adapter, changed, 1));
  assert.equal(first.recordId, second.recordId);
  assert.notEqual(first.payloadHash, second.payloadHash);
  assert.equal(bt.Identity.reconcile([second], [first])[0].status, "KEPT_OVERLAP");
});

test("incoming strong identity variations are retained within the same file", () => {
  const bt = context().BT;
  const adapter = bt.SourceRegistry.bySourceFormatId("alpha");
  const original = { posted_date: "2026-01-01", reference_id: "REF-001", payee: "SAMPLE", address: "", amount: -10 };
  const changed = { ...original, amount: -11 };
  const rows = [original, changed].map((fields) => Object.assign({ fields }, bt.Identity.decorate(adapter, fields, 1)));
  assert.deepEqual(bt.Identity.reconcile(rows, []).map((item) => item.status), ["NEW", "KEPT_OVERLAP"]);
});

test("weak same-ID different-payload collision is retained", () => {
  const bt = context().BT;
  const adapter = bt.SourceRegistry.bySourceFormatId("beta_skyline");
  const fields = { transaction_date: "2026-01-01", posted_date: "2026-01-02", amount: -5, description: "SAMPLE", transaction_type: "Sale", memo: "", category: "Other" };
  const row = Object.assign({ fields }, bt.Identity.decorate(adapter, fields, 1));
  const existing = [{ recordId: row.recordId, payloadHash: "different", identityConfidence: "WEAK" }];
  assert.equal(bt.Identity.reconcile([row], existing)[0].status, "KEPT_OVERLAP");
});

test("shared mapped fields decide exact duplicates and changed overlaps", () => {
  const bt = context().BT;
  const existing = { recordId: "old", identityBasis: "reference_id", fields: { reference_id: "REF-0007", transaction_date: "2026-05-01", amount: "12.00", description: "Sample Store", memo: "old only" } };
  const exact = { recordId: "new", payloadHash: "new-payload", identityBasis: "reference_id", fields: { reference_id: "ref 7", transaction_date: "05/01/2026", amount: "$12.000", description: "sample-store" } };
  assert.equal(bt.Identity.reconcile([exact], [existing])[0].status, "DUPLICATE");
  const changed = { ...exact, fields: { ...exact.fields, amount: "$13.00" } };
  const result = bt.Identity.reconcile([changed], [existing])[0];
  assert.equal(result.status, "KEPT_OVERLAP");
  assert.deepEqual(JSON.parse(JSON.stringify(result.differences)), { amount: { old: "12.00", incoming: "$13.00" } });
  assert.notEqual(result.row.recordId, existing.recordId);
  assert.equal(bt.Identity.reconcile([{ ...exact, identityBasis: "transaction_id" }], [existing])[0].status, "NEW");
});

test("Delta Date aliases Run Date without treating both as separate data", () => {
  const bt = context().BT;
  const header = "Date,Account,Account Number,Action,Symbol,Description,Type,Price ($),Quantity,Commission ($),Fees ($),Accrued Interest ($),Amount ($),Settlement Date";
  const row = "05/01/2026,SAMPLE,Z26-7111111-1,BUY,SAMP,SAMPLE FUND,Cash,1,1,0,0,0,-1,05/03/2026";
  const result = bt.Adapters.analyze(`${header}\n${row}`, "delta.csv");
  assert.equal(result.records[0].fields.transaction_date, "2026-05-01");
  assert.equal(result.records[0].fields.account_last4, "11-1");
  assert.throws(() => bt.Adapters.analyze(`Run Date,${header}\n05/01/2026,${row}`, "delta.csv"), /AMBIGUOUS_SOURCE_HEADER/);
});

test("a Config Header Alias routes and parses a renamed header without changing mapping or identity", () => {
  const bt = context().BT;
  const text = fs.readFileSync("tests/fixtures/wallet-transactions.csv", "utf8");
  const renamed = text.replace('"description"', '"merchant"');
  const alias = { sourceFormatId: "wallet_4", expectedHeader: "description", alternateHeader: "merchant", enabled: true };
  const config = { ...routingConfiguration(bt), headerAliases: [alias] };
  const original = bt.Adapters.analyze(text, "export.csv", routingConfiguration(bt));
  const result = bt.Adapters.analyze(renamed, "export.csv", config);
  assert.equal(result.adapter.sourceFormatId, "wallet_4");
  assert.equal(result.records[0].fields.counterparty, "Sample payment");
  assert.deepEqual(result.records.map((record) => record.recordId), original.records.map((record) => record.recordId), "identity is unchanged");
  assert.deepEqual(result.records.map((record) => record.payloadHash), original.records.map((record) => record.payloadHash));
  assert.throws(() => bt.Adapters.analyze(renamed, "export.csv", routingConfiguration(bt)), /UNKNOWN_SOURCE/, "without the alias the header is unknown");
  assert.throws(() => bt.Adapters.analyze(renamed, "export.csv", { ...config, headerAliases: [{ ...alias, enabled: false }] }), /UNKNOWN_SOURCE/, "a disabled alias does nothing");
  assert.throws(() => bt.Adapters.analyze(text.replace('"description"', '"description","merchant"').replace(/("Sample (payment|credit)")/g, '$1,""'), "export.csv", config),
    /AMBIGUOUS_SOURCE_HEADER/, "the expected header and its alias together are ambiguous");
  const resolved = bt.SourceRegistry.resolveFormat("wallet_4", config);
  const registered = bt.SourceRegistry.bySourceFormatId("wallet_4");
  assert.deepEqual(JSON.parse(JSON.stringify(resolved.headerAliases)), { description: ["merchant"] });
  ["mapping", "weakFields", "strongIdFields", "payloadFields", "destinationHeaders"].forEach((key) => assert.equal(resolved[key], registered[key], `${key} is untouched`));
  assert.deepEqual(JSON.parse(JSON.stringify(bt.SourceRegistry.resolveFormat("wallet_15", config).headerAliases)), {}, "another format is unaffected");
});

test("Config Header Aliases are validated fail-closed and the section is optional", () => {
  const bt = context().BT;
  const rows = (aliases) => bt.Setup.horizontalRows({ accounts: {}, sourceFormats: {}, rules: bt.SourceRegistry.defaultDetectionRules(), headerAliases: aliases });
  const validate = (aliases) => bt.Setup.validateConfigValues(rows(aliases));
  const alias = (overrides) => ({ sourceFormatId: "wallet_4", expectedHeader: "description", alternateHeader: "merchant", enabled: true, ...overrides });
  assert.deepEqual(JSON.parse(JSON.stringify(validate([alias({ expectedHeader: " Description " })]).headerAliases)), [alias()], "the expected header is stored as the format's own header");
  assert.throws(() => validate([alias({ sourceFormatId: "missing" })]), /INVALID_CONFIG_HEADER_ALIAS_SOURCE_FORMAT/);
  assert.throws(() => validate([alias({ expectedHeader: "memo" })]), /INVALID_CONFIG_HEADER_ALIAS_EXPECTED/);
  assert.throws(() => validate([alias({ alternateHeader: "" })]), /INVALID_CONFIG_HEADER_ALIAS_VALUE/);
  assert.throws(() => validate([alias({ alternateHeader: "merchant,details" })]), /INVALID_CONFIG_HEADER_ALIAS_VALUE/);
  assert.throws(() => validate([alias({ enabled: "maybe" })]), /INVALID_CONFIG_HEADER_ALIAS_ENABLED/);
  ["amount", "Name", "Transaction ID", "Record ID"].forEach((alternateHeader) => {
    assert.throws(() => validate([alias({ alternateHeader })]), /CONFLICTING_CONFIG_HEADER_ALIAS/, `${alternateHeader} is already recognized`);
  });
  assert.throws(() => validate([alias(), alias({ expectedHeader: "id", alternateHeader: " MERCHANT " })]), /DUPLICATE_CONFIG_HEADER_ALIAS/);
  assert.equal(validate([alias(), alias({ sourceFormatId: "wallet_15", expectedHeader: "Name" })]).headerAliases.length, 2, "formats are scoped separately");
  const earlier = rows([alias()]).map((row) => row.slice(0, 22));
  assert.deepEqual(Array.from(bt.Setup.validateConfigValues(earlier).headerAliases), [], "a Config from before the section existed has no aliases");
  assert.deepEqual(Array.from(bt.Setup.extractConfiguration(earlier).headerAliases), []);
  const wrong = rows([]);
  wrong[2][25] = "Header";
  assert.throws(() => bt.Setup.validateConfigValues(wrong), /PROJECT_CONFIG_SECTION_SCHEMA_MISMATCH/);
});

test("stable ledger key preserves identity across destination rename", () => {
  const bt = context().BT;
  const adapter = bt.SourceRegistry.bySourceFormatId("alpha");
  const renamed = Object.assign({}, adapter, { destinationTab: "My Alpha Ledger" });
  const fields = { posted_date: "2026-09-01", reference_id: "SAMPLE-1", payee: "SAMPLE", address: "", amount: "-1" };
  assert.equal(bt.Identity.decorate(adapter, fields, 1).recordId, bt.Identity.decorate(renamed, fields, 1).recordId);
});

test("canonical fields, display headers, and account aliases are unique", () => {
  const bt = context().BT;
  assert.equal(new Set(bt.Schema.fieldOrder).size, bt.Schema.fieldOrder.length);
  const displayHeaders = bt.Schema.fieldOrder.map((field) => bt.Schema.displayNames[field]);
  assert.ok(displayHeaders.every(Boolean));
  assert.equal(new Set(displayHeaders).size, displayHeaders.length);

  for (const account of bt.SourceRegistry.allAccounts()) {
    const formats = bt.SourceRegistry.all().filter((format) => format.accountId === account.accountId);
    const aliases = new Map();
    for (const format of formats) {
      for (const field of format.fields) {
        assert.ok(bt.Schema.fieldOrder.includes(field));
        for (const alias of bt.Schema.aliasesForField(format, field)) {
          const prior = aliases.get(alias);
          assert.ok(!prior || prior === field, `${account.accountId} alias ${alias} maps to both ${prior} and ${field}`);
          aliases.set(alias, field);
        }
      }
    }
    const subset = bt.Schema.fieldsForAccount(account.accountId);
    assert.equal(new Set(subset).size, subset.length);
    assert.deepEqual(subset, bt.Schema.fieldOrder.filter((field) => formats.some((format) => format.fields.includes(field))));
  }
});

test("resolved routing writes to the installed destination while retaining stable identity", () => {
  const bt = context().BT;
  const config = routingConfiguration(bt);
  config.accounts.alpha = { enabled: true, stableLedgerKey: "Alpha", destinationTab: "My Alpha Ledger", installedSheetId: 7 };
  const adapter = bt.SourceRegistry.detect(["Posted Date", "Reference Number", "Payee", "Address", "Amount"], "alpha.csv", config, true, []);
  assert.equal(adapter.destinationTab, "My Alpha Ledger");
  assert.equal(adapter.stableLedgerKey, "Alpha");
  assert.equal(adapter.installedSheetId, 7);
});

test("account numbers keep only their last four; transaction and receipt IDs are preserved", () => {
  const { Sanitizer } = context().BT;
  assert.equal(Sanitizer.redact("Z12345678"), "5678");
  assert.equal(Sanitizer.redact("TRANSFER TO Z12345678 DONE"), "TRANSFER TO 5678 DONE");
  assert.equal(Sanitizer.redact("VS Z26-7111111-1"), "VS 11-1");
  assert.equal(Sanitizer.redact("VS Z32-111111"), "VS 1111");
  assert.equal(Sanitizer.redact("RECEIPT 123456789 ID TX-123456789012"), "RECEIPT 123456789 ID TX-123456789012");
  assert.equal(Sanitizer.redact("Z123456789"), "Z123456789", "nine digits after Z is not the Delta form");
  assert.equal(Sanitizer.accountValue("Z12345678"), "5678");
  assert.equal(Sanitizer.accountValue("123456789"), "6789");
  assert.equal(Sanitizer.accountValue(123456789), "6789");
  assert.equal(Sanitizer.accountValue("Z26-7111111-1"), "11-1");
  ["1234", "11-1", "Brokerage", "Account Total", "", 12.5].forEach((value) => assert.equal(Sanitizer.accountValue(value), value, String(value)));
  assert.ok(Sanitizer.accountHeaderPattern.test("Account Number"));
  assert.ok(Sanitizer.accountHeaderPattern.test("Acct #"));
  assert.ok(Sanitizer.accountHeaderPattern.test("Routing Number"));
  ["Transaction ID", "Receipt Number", "Account Name", "Amount"].forEach((header) => assert.equal(Sanitizer.accountHeaderPattern.test(header), false, header));
});

test("outside-ledger findings are summarized once per sheet and column without original values", () => {
  const { Sanitizer } = context().BT;
  const findings = (count, column, header) => Array.from({ length: count }, (_, index) => ({
    name: "Delta Positions", row: 4 + index, column, header, value: String(1000 + index), manual: false
  }));
  const lines = Sanitizer.summarizeExternal([...findings(2000, 2, "Account Number"), ...findings(2, 5, ""),
    { name: "Delta Positions", row: 9, column: 3, header: "Account Number", value: "5678", manual: true }]);
  assert.deepEqual(JSON.parse(JSON.stringify(lines)), [
    { sheet: "Delta Positions", manual: false, text: "Delta Positions — Account Number (B): first B4 → 1000; 2000 cells" },
    { sheet: "Delta Positions", manual: false, text: "Delta Positions — Column E: first E4 → 1000; 2 cells" },
    { sheet: "Delta Positions", manual: true, text: "Delta Positions — Account Number (C): 1 cell produced by formulas — correct manually" }
  ]);
  assert.equal(Sanitizer.columnLetters(43), "AQ");
});
