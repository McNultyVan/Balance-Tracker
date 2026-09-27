import assert from "node:assert/strict";
import fs from "node:fs";
import { readJson } from "./dev-target.mjs";

const PLACEHOLDER_PREFIX = "REPLACE_WITH_";

function configured(object, key, source) {
  const value = object[key];
  assert.equal(typeof value, "string", `${source}.${key} must be a string`);
  assert.ok(value.length > 0 && !value.startsWith(PLACEHOLDER_PREFIX), `${source}.${key} is not configured`);
  return value;
}

export function validateProductionTarget(claspProject, localConfig, configuredDevIdentifiers = {}) {
  assert.equal(localConfig.environment, "PRODUCTION", "local environment must be PRODUCTION");
  const claspUser = configured(localConfig, "claspUser", "production config");
  const expectedGoogleAccount = configured(localConfig, "expectedGoogleAccount", "production config");
  const productionScriptId = configured(localConfig, "productionScriptId", "production config");
  const productionSpreadsheetId = configured(localConfig, "productionSpreadsheetId", "production config");
  const devScriptId = configured(localConfig, "devScriptId", "production config");
  const devSpreadsheetId = configured(localConfig, "devSpreadsheetId", "production config");
  assert.ok(expectedGoogleAccount.includes("@"), "expected Google account must be an email address");
  assert.equal(claspProject.scriptId, productionScriptId, "clasp scriptId does not match production config");
  const parentId = Array.isArray(claspProject.parentId) ? claspProject.parentId[0] : claspProject.parentId;
  assert.equal(parentId, productionSpreadsheetId, "clasp parentId does not match production workbook");
  assert.notEqual(productionScriptId, devScriptId, "DEV and production scripts must differ");
  assert.notEqual(productionSpreadsheetId, devSpreadsheetId, "DEV and production workbooks must differ");
  for (const configuredScriptId of configuredDevIdentifiers.scriptIds || []) {
    assert.notEqual(productionScriptId, configuredScriptId, "production script overlaps a configured DEV script");
  }
  for (const configuredSpreadsheetId of configuredDevIdentifiers.spreadsheetIds || []) {
    assert.notEqual(productionSpreadsheetId, configuredSpreadsheetId, "production workbook overlaps a configured DEV workbook");
  }
  assert.equal(claspProject.rootDir ?? ".", ".", "clasp rootDir must be the repository root");
  return { claspUser, expectedGoogleAccount, productionScriptId, productionSpreadsheetId };
}

export function loadAndValidateProductionTarget() {
  assert.ok(fs.existsSync(".clasp.production.json"), ".clasp.production.json is required");
  assert.ok(fs.existsSync(".budget-tracker.production.json"), ".budget-tracker.production.json is required");
  const configuredDevIdentifiers = { scriptIds: [], spreadsheetIds: [] };
  if (fs.existsSync(".clasp.json")) {
    const devClasp = readJson(".clasp.json");
    if (devClasp.scriptId) configuredDevIdentifiers.scriptIds.push(devClasp.scriptId);
    const parents = Array.isArray(devClasp.parentId) ? devClasp.parentId : [devClasp.parentId];
    configuredDevIdentifiers.spreadsheetIds.push(...parents.filter(Boolean));
  }
  if (fs.existsSync(".budget-tracker.local.json")) {
    const devConfig = readJson(".budget-tracker.local.json");
    if (devConfig.devScriptId) configuredDevIdentifiers.scriptIds.push(devConfig.devScriptId);
    if (devConfig.devSpreadsheetId) configuredDevIdentifiers.spreadsheetIds.push(devConfig.devSpreadsheetId);
  }
  return validateProductionTarget(readJson(".clasp.production.json"), readJson(".budget-tracker.production.json"), configuredDevIdentifiers);
}
