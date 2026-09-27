import assert from "node:assert/strict";
import test from "node:test";
import { validateDevTarget } from "../scripts/dev-target.mjs";

function validPair() {
  return {
    clasp: {
      scriptId: "dev-script",
      projectId: "dev-project",
      parentId: "dev-sheet",
      rootDir: "."
    },
    local: {
      environment: "DEV",
      claspUser: "budget-tracker-dev",
      expectedGoogleAccount: "owner@example.com",
      devScriptId: "dev-script",
      devProjectId: "dev-project",
      devSpreadsheetId: "dev-sheet",
      productionSpreadsheetId: "production-sheet"
    }
  };
}

test("valid DEV target is accepted", () => {
  const pair = validPair();
  const result = validateDevTarget(pair.clasp, pair.local);
  assert.equal(result.devSpreadsheetId, "dev-sheet");
});

test("production workbook cannot be the DEV target", () => {
  const pair = validPair();
  pair.local.productionSpreadsheetId = "dev-sheet";
  assert.throws(() => validateDevTarget(pair.clasp, pair.local), /must differ/);
});

test("mismatched clasp script fails closed", () => {
  const pair = validPair();
  pair.clasp.scriptId = "other-script";
  assert.throws(() => validateDevTarget(pair.clasp, pair.local), /scriptId does not match/);
});

test("placeholder configuration is rejected", () => {
  const pair = validPair();
  pair.local.devProjectId = "REPLACE_WITH_STANDARD_CLOUD_PROJECT_ID";
  assert.throws(() => validateDevTarget(pair.clasp, pair.local), /not configured/);
});

test("manual upload guard does not require an unapproved Cloud project", () => {
  const pair = validPair();
  delete pair.clasp.projectId;
  delete pair.local.devProjectId;
  const result = validateDevTarget(pair.clasp, pair.local, { requireCloudProject: false });
  assert.equal(result.devProjectId, null);
  assert.equal(result.devSpreadsheetId, "dev-sheet");
});
