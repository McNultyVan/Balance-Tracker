import assert from "node:assert/strict";
import test from "node:test";
import { loadAppsScript } from "./load-apps-script.mjs";

function makeProperties(values) {
  return {
    getProperty(name) {
      return Object.hasOwn(values, name) ? values[name] : null;
    },
    setProperty(name, value) { values[name] = value; },
    deleteProperty(name) { delete values[name]; }
  };
}

test("build information is read-only and reports configured state", () => {
  const context = loadAppsScript({
    BT_BUILD_ID: "build-123",
    PropertiesService: {
      getScriptProperties: () => makeProperties({ ENVIRONMENT: "DEV", DEV_SPREADSHEET_ID: "dev-sheet" })
    },
    ScriptApp: { getScriptId: () => "dev-script" },
    SpreadsheetApp: {}
  });

  const result = context.btBuildInfo();
  assert.deepEqual(JSON.parse(JSON.stringify(result)), {
    buildId: "build-123",
    environment: "DEV",
    hasDevSpreadsheetId: true,
    hasInstallationSpreadsheetId: false,
    buildEnvironment: null,
    scriptId: "dev-script"
  });
});

test("production installation binds only the active spreadsheet", () => {
  const values = { ENVIRONMENT: "PRODUCTION" };
  const active = { getId: () => "production-sheet" };
  const context = loadAppsScript({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    PropertiesService: { getScriptProperties: () => makeProperties(values) },
    ScriptApp: { getScriptId: () => "production-script" },
    SpreadsheetApp: { getActiveSpreadsheet: () => active }
  });
  assert.throws(() => context.BT.Util.requireInstallationSpreadsheet(), /INSTALLATION_SETUP_REQUIRED/);
  assert.equal(context.BT.Util.requireInstallationSpreadsheet({ allowUninitialized: true }).getId(), "production-sheet");
  context.BT.Util.bindInstallationSpreadsheet(active);
  assert.equal(values.INSTALLATION_SPREADSHEET_ID, "production-sheet");
  assert.equal(context.BT.Util.requireInstallationSpreadsheet().getId(), "production-sheet");
});

test("production build bootstraps an unconfigured bound spreadsheet", () => {
  const values = {};
  const active = { getId: () => "new-sheet" };
  const context = loadAppsScript({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    PropertiesService: { getScriptProperties: () => makeProperties(values) },
    ScriptApp: { getScriptId: () => "production-script" },
    SpreadsheetApp: { getActiveSpreadsheet: () => active }
  });
  assert.equal(context.BT.Util.requireInstallationSpreadsheet({ allowUninitialized: true }).getId(), "new-sheet");
  context.BT.Util.bindInstallationSpreadsheet(active);
  assert.equal(values.ENVIRONMENT, "PRODUCTION");
  assert.equal(values.INSTALLATION_SPREADSHEET_ID, "new-sheet");
});

test("production installation rejects a different active spreadsheet", () => {
  const values = { ENVIRONMENT: "PRODUCTION", INSTALLATION_SPREADSHEET_ID: "bound-sheet" };
  const context = loadAppsScript({
    BT_BUILD_ENVIRONMENT: "PRODUCTION",
    PropertiesService: { getScriptProperties: () => makeProperties(values) },
    ScriptApp: { getScriptId: () => "production-script" },
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getId: () => "other-sheet" }) }
  });
  assert.throws(() => context.BT.Util.requireInstallationSpreadsheet(), /ACTIVE_WORKBOOK_MISMATCH/);
});

test("DEV guard fails closed when environment is missing", () => {
  const context = loadAppsScript({
    PropertiesService: { getScriptProperties: () => makeProperties({}) },
    ScriptApp: { getScriptId: () => "script" },
    SpreadsheetApp: { openById: () => assert.fail("openById must not run") }
  });

  assert.throws(() => context.BT.Util.requireDevSpreadsheet(), /DEV_ENVIRONMENT_REQUIRED/);
});

test("read-only integration reports missing required ledger sheets", () => {
  const context = loadAppsScript({
    BT_BUILD_ID: "build-456",
    PropertiesService: {
      getScriptProperties: () => makeProperties({ ENVIRONMENT: "DEV", DEV_SPREADSHEET_ID: "dev-sheet" })
    },
    ScriptApp: { getScriptId: () => "script" },
    SpreadsheetApp: {
      openById: () => ({
        getId: () => "dev-sheet",
        getSheets: () => [{ getName: () => "Alpha" }, { getName: () => "Gamma Depot" }]
      })
    }
  });

  const result = context.btIntegrationRunReadOnly();
  assert.equal(result.requiredLedgerCount, 10);
  assert.equal(result.missingRequiredLedgers.length, 8);
  assert.ok(result.missingRequiredLedgers.includes("Beta Skyline"));
});
