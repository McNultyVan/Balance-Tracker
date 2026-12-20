import assert from "node:assert/strict";
import fs from "node:fs";
import test from "node:test";
import { validateProductionTarget } from "../scripts/production-target.mjs";

function validPair() {
  return {
    clasp: { scriptId: "prod-script", parentId: "prod-sheet", rootDir: "." },
    local: {
      environment: "PRODUCTION",
      claspUser: "budget-tracker-production",
      expectedGoogleAccount: "owner@example.com",
      productionScriptId: "prod-script",
      productionSpreadsheetId: "prod-sheet",
      devScriptId: "dev-script",
      devSpreadsheetId: "dev-sheet"
    }
  };
}

test("valid production target is accepted", () => {
  const pair = validPair();
  assert.equal(validateProductionTarget(pair.clasp, pair.local).productionSpreadsheetId, "prod-sheet");
});

test("production target rejects DEV script and workbook overlap", () => {
  const scriptPair = validPair();
  scriptPair.local.devScriptId = "prod-script";
  assert.throws(() => validateProductionTarget(scriptPair.clasp, scriptPair.local), /scripts must differ/);
  const sheetPair = validPair();
  sheetPair.local.devSpreadsheetId = "prod-sheet";
  assert.throws(() => validateProductionTarget(sheetPair.clasp, sheetPair.local), /workbooks must differ/);
});

test("production target rejects overlap with every discovered DEV identifier", () => {
  const scriptPair = validPair();
  assert.throws(() => validateProductionTarget(scriptPair.clasp, scriptPair.local, {
    scriptIds: ["older-dev-script", "prod-script"], spreadsheetIds: ["older-dev-sheet"]
  }), /configured DEV script/);
  const sheetPair = validPair();
  assert.throws(() => validateProductionTarget(sheetPair.clasp, sheetPair.local, {
    scriptIds: ["older-dev-script"], spreadsheetIds: ["older-dev-sheet", "prod-sheet"]
  }), /configured DEV workbook/);
});

test("production target rejects mismatched parent and placeholders", () => {
  const mismatch = validPair();
  mismatch.clasp.parentId = "other-sheet";
  assert.throws(() => validateProductionTarget(mismatch.clasp, mismatch.local), /parentId does not match/);
  const placeholder = validPair();
  placeholder.local.productionScriptId = "REPLACE_WITH_PRODUCTION_SCRIPT_ID";
  assert.throws(() => validateProductionTarget(placeholder.clasp, placeholder.local), /not configured/);
});

test("production installer command is upload-only and does not invoke the engineering gate", () => {
  const packageJson = JSON.parse(fs.readFileSync("package.json", "utf8"));
  assert.equal(packageJson.scripts["push:prod:manual"], "node scripts/push-production.mjs");
  assert.ok(!packageJson.scripts["push:prod:manual"].includes("check"));
});

test("published installation procedure ends at Setup without verification exercises", () => {
  const guide = fs.readFileSync("docs/INSTALL.md", "utf8");
  const procedure = guide.split(/^## /m).find((section) => section.startsWith("Installation\n"));
  assert.ok(procedure, "installation section is required");
  assert.doesNotMatch(procedure, /\btests?\b|health audit|sample data|sample import|first-import|import verification/i);
  assert.match(procedure, /Setup \/ Repair Configuration/);
});
