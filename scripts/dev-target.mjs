import assert from "node:assert/strict";
import fs from "node:fs";

const PLACEHOLDER_PREFIX = "REPLACE_WITH_";

export function readJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, "utf8"));
}

function requireConfiguredString(object, key, fileName) {
  const value = object[key];
  assert.equal(typeof value, "string", `${fileName}.${key} must be a string`);
  assert.ok(value.length > 0, `${fileName}.${key} must not be blank`);
  assert.ok(!value.startsWith(PLACEHOLDER_PREFIX), `${fileName}.${key} is not configured`);
  return value;
}

export function validateDevTarget(claspProject, localConfig, options = {}) {
  assert.equal(localConfig.environment, "DEV", "local environment must be DEV");

  const claspUser = requireConfiguredString(localConfig, "claspUser", "local config");
  const expectedGoogleAccount = requireConfiguredString(localConfig, "expectedGoogleAccount", "local config");
  const devScriptId = requireConfiguredString(localConfig, "devScriptId", "local config");
  const devProjectId = options.requireCloudProject === false ? null : requireConfiguredString(localConfig, "devProjectId", "local config");
  const devSpreadsheetId = requireConfiguredString(localConfig, "devSpreadsheetId", "local config");
  const productionSpreadsheetId = requireConfiguredString(
    localConfig,
    "productionSpreadsheetId",
    "local config"
  );

  assert.ok(expectedGoogleAccount.includes("@"), "expected Google account must be an email address");
  assert.equal(claspProject.scriptId, devScriptId, "clasp scriptId does not match DEV config");
  if (options.requireCloudProject !== false) assert.equal(claspProject.projectId, devProjectId, "clasp projectId does not match DEV config");

  const parentId = Array.isArray(claspProject.parentId) ? claspProject.parentId[0] : claspProject.parentId;
  assert.equal(parentId, devSpreadsheetId, "clasp parentId does not match DEV workbook");
  assert.notEqual(devSpreadsheetId, productionSpreadsheetId, "DEV and production workbooks must differ");
  assert.equal(claspProject.rootDir ?? ".", ".", "clasp rootDir must be the repository root");

  return {
    claspUser,
    expectedGoogleAccount,
    devScriptId,
    devProjectId,
    devSpreadsheetId
  };
}

export function loadAndValidateDevTarget(options = {}) {
  assert.ok(fs.existsSync(".clasp.json"), ".clasp.json is required for DEV commands");
  assert.ok(
    fs.existsSync(".budget-tracker.local.json"),
    ".budget-tracker.local.json is required for DEV commands"
  );
  return validateDevTarget(readJson(".clasp.json"), readJson(".budget-tracker.local.json"), options);
}
