import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const sourceFiles = [
  "src/00_Namespace.gs",
  "src/Config.gs",
  "src/CsvParser.gs",
  "src/Schema.gs",
  "src/SourceRegistry.gs",
  "src/Identity.gs",
  "src/Adapters.gs",
  "src/Util.gs",
  "src/Tables.gs",
  "src/Setup.gs",
  "src/ProductionSetup.gs",
  "src/ProjectSheets.gs",
  "src/Backup.gs",
  "src/Reporting.gs",
  "src/DriveInbox.gs",
  "src/LedgerWriter.gs",
  "src/ImportApproval.gs",
  "src/ImportController.gs",
  "src/HealthAudit.gs",
  "src/Sanitizer.gs",
  "src/Review.gs",
  "src/Menu.gs",
  "src/IntegrationEntrypoints.gs"
];

const testInstallation = fs.readFileSync(path.join(root, "tests", "fixtures", "installation.test.json"), "utf8");

// Every test runs against the tracked synthetic installation, never the ignored local config or its
// generated .gs file. A test that needs a different installation passes overrides.installationConfig.
export function loadAppsScript(overrides = {}) {
  const { installationConfig, ...globals } = overrides;
  const context = vm.createContext({ ...globals });
  const installation = installationConfig === undefined ? testInstallation : JSON.stringify(installationConfig);
  vm.runInContext(`var BT_INSTALLATION_CONFIG = ${installation};`, context, { filename: "tests/fixtures/installation.test.json" });
  for (const relativePath of sourceFiles) {
    const code = fs.readFileSync(path.join(root, relativePath), "utf8");
    vm.runInContext(code, context, { filename: relativePath });
  }
  return context;
}
