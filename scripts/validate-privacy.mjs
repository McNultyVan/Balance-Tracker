import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { validateInstallationConfig } from "./generate-installation-config.mjs";

const fixtureDirectory = path.resolve("tests", "fixtures");
const metadata = JSON.parse(fs.readFileSync(path.join(fixtureDirectory, "metadata.json"), "utf8"));
const testInstallation = validateInstallationConfig(JSON.parse(fs.readFileSync(path.join(fixtureDirectory, "installation.test.json"), "utf8")));
const expectedSourceFormats = new Set(testInstallation.sourceFormats.map((format) => format.sourceFormatId));

assert.deepEqual(new Set(metadata.map((entry) => entry.sourceFormat)), expectedSourceFormats, "fixture metadata must cover every source format in the test installation");
for (const entry of metadata) {
  assert.ok(!/\d{4}/.test(entry.file), `fixture filename may contain account evidence: ${entry.file}`);
  const content = fs.readFileSync(path.join(fixtureDirectory, entry.file), "utf8");
  const dataLines = content.split(/\r?\n/).slice(1).filter(Boolean);
  assert.ok(dataLines.length > 0, `${entry.file} must contain fabricated rows`);
  assert.ok(dataLines.every((line) => /SAMPLE/i.test(line)), `${entry.file} rows must be visibly fabricated`);
}

const gitignore = fs.readFileSync(".gitignore", "utf8").split(/\r?\n/);
for (const privatePath of [".clasp.json", ".clasprc.json", ".budget-tracker.local.json", ".clasp.production.json", ".budget-tracker.production.json"]) {
  assert.ok(gitignore.includes(privatePath), `${privatePath} must be git-ignored`);
}

// The installation config and its generated script hold real account data: both must stay ignored,
// including after the `!config/*.json` exception, which git check-ignore resolves in order.
const localConfigPath = "config/installation.local.json";
const generatedConfigPath = "src/GeneratedInstallationConfig.gs";
for (const privatePath of [localConfigPath, generatedConfigPath]) {
  assert.ok(gitignore.includes(privatePath), `${privatePath} must be git-ignored`);
  assert.doesNotThrow(() => execFileSync("git", ["check-ignore", "-q", "--no-index", privatePath]), `${privatePath} must be ignored by git`);
}
validateInstallationConfig(JSON.parse(fs.readFileSync("config/installation.example.json", "utf8")));

// When the private installation config is present, none of its identifying values may appear in a
// tracked path or file. Values the synthetic test installation also uses (generic headers or words)
// are public by construction and skipped. Matches are reported without echoing the private value.
if (fs.existsSync(localConfigPath)) {
  const local = JSON.parse(fs.readFileSync(localConfigPath, "utf8"));
  const publicValues = new Set();
  JSON.stringify(testInstallation, (_key, value) => {
    if (typeof value === "string") publicValues.add(value.toLowerCase());
    if (value && typeof value === "object" && !Array.isArray(value)) Object.keys(value).forEach((key) => publicValues.add(key.toLowerCase()));
    return value;
  });
  const terms = new Set([local.destinationWorkbook]);
  local.accounts.forEach((account) => [account.accountId, account.destinationTab, account.stableLedgerKey, account.ledgerTitle].forEach((value) => terms.add(value)));
  local.sourceFormats.forEach((format) => terms.add(format.sourceFormatId));
  local.detectionRules.forEach((rule) => terms.add(rule.evidenceValue));
  const privateTerms = [...terms].filter((term) => typeof term === "string" && term.trim().length >= 3 && !publicValues.has(term.toLowerCase()));
  const escape = (value) => value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const patterns = privateTerms.map((term) => new RegExp(`(?<![A-Za-z0-9])${escape(term)}(?![A-Za-z0-9])`, "i"));
  const tracked = execFileSync("git", ["ls-files", "-z", "--", "src", "scripts", "tests", "docs", "config", "README.md", "AGENTS.md"], { encoding: "utf8" })
    .split("\0").filter(Boolean);
  const findings = [];
  for (const file of tracked) {
    if (!fs.existsSync(file)) continue;
    if (patterns.some((pattern) => pattern.test(file))) findings.push(`${file} (path)`);
    fs.readFileSync(file, "utf8").split(/\r?\n/).forEach((line, index) => {
      if (patterns.some((pattern) => pattern.test(line))) findings.push(`${file}:${index + 1}`);
    });
  }
  assert.deepEqual(findings, [], `private installation values appear in tracked files:\n${findings.join("\n")}`);
}

for (const directory of ["src", "tests", "scripts"]) {
  const stack = [directory];
  while (stack.length) {
    const current = stack.pop();
    for (const entry of fs.readdirSync(current, { withFileTypes: true })) {
      const file = path.join(current, entry.name);
      if (entry.isDirectory()) stack.push(file);
      if (!entry.isFile() || file.includes(path.join("tests", "fixtures"))) continue;
      const content = fs.readFileSync(file, "utf8");
      assert.ok(!/-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----/.test(content), `private key marker in ${file}`);
      assert.ok(!/AIza[0-9A-Za-z_-]{20,}/.test(content), `Google API key pattern in ${file}`);
    }
  }
}

console.log("Sanitized fixtures, local configuration boundaries, and secret patterns are valid.");
