import fs from "node:fs";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const localPath = path.join(root, "config", "installation.local.json");
const generatedPath = path.join(root, "src", "GeneratedInstallationConfig.gs");
const evidenceTypes = ["FILENAME_CONTAINS", "ACCOUNT_LAST4"];

function fail(message) {
  throw new Error(`installation config: ${message}`);
}

function requireString(value, where) {
  if (typeof value !== "string" || !value.trim()) fail(`${where} must be a non-empty string`);
}

function requireStringArray(value, where, optional) {
  if (value === undefined && optional) return;
  if (!Array.isArray(value) || value.some((item) => typeof item !== "string")) fail(`${where} must be an array of strings`);
}

function requireNullableString(value, where) {
  if (value !== undefined && value !== null) requireString(value, where);
}

function requirePattern(value, where) {
  requireNullableString(value, where);
  if (!value) return;
  try {
    new RegExp(value);
  } catch (error) {
    fail(`${where} does not compile: ${error.message}`);
  }
}

function requireUnique(values, where) {
  const seen = new Set();
  values.forEach((value) => {
    if (seen.has(value)) fail(`duplicate ${where}: ${value}`);
    seen.add(value);
  });
}

function requireObject(value, where, optional) {
  if (value === undefined && optional) return;
  if (!value || typeof value !== "object" || Array.isArray(value)) fail(`${where} must be an object`);
}

export function validateInstallationConfig(data) {
  requireObject(data, "root");
  requireString(data.destinationWorkbook, "destinationWorkbook");
  if (!Array.isArray(data.accounts) || !data.accounts.length) fail("accounts must be a non-empty array");
  if (!Array.isArray(data.sourceFormats) || !data.sourceFormats.length) fail("sourceFormats must be a non-empty array");
  if (!Array.isArray(data.detectionRules)) fail("detectionRules must be an array");

  data.accounts.forEach((account, index) => {
    const where = `accounts[${index}]`;
    requireObject(account, where);
    requireString(account.accountId, `${where}.accountId`);
    requireString(account.destinationTab, `${where}.destinationTab`);
    requireNullableString(account.stableLedgerKey, `${where}.stableLedgerKey`);
    requireNullableString(account.ledgerTitle, `${where}.ledgerTitle`);
  });
  requireUnique(data.accounts.map((account) => account.accountId), "accountId");
  requireUnique(data.accounts.map((account) => account.destinationTab), "destinationTab");
  const accountIds = new Set(data.accounts.map((account) => account.accountId));

  data.sourceFormats.forEach((format, index) => {
    const where = `sourceFormats[${index}]`;
    requireObject(format, where);
    requireString(format.sourceFormatId, `${where}.sourceFormatId`);
    requireString(format.accountId, `${where}.accountId`);
    if (!accountIds.has(format.accountId)) fail(`${where}.accountId is not a registered account: ${format.accountId}`);
    requireString(format.formatDescription, `${where}.formatDescription`);
    if (!Array.isArray(format.acceptedHeaders) || !format.acceptedHeaders.length) fail(`${where}.acceptedHeaders must be a non-empty array`);
    format.acceptedHeaders.forEach((headers, headerIndex) => requireStringArray(headers, `${where}.acceptedHeaders[${headerIndex}]`));
    requireObject(format.mapping, `${where}.mapping`);
    Object.values(format.mapping).forEach((field) => requireString(field, `${where}.mapping value`));
    requireString(format.dataThroughField, `${where}.dataThroughField`);
    requireStringArray(format.strongIdFields, `${where}.strongIdFields`, true);
    requireStringArray(format.weakFields, `${where}.weakFields`, true);
    requireStringArray(format.prohibitedFields, `${where}.prohibitedFields`, true);
    if (format.payloadFields !== null) requireStringArray(format.payloadFields, `${where}.payloadFields`, true);
    requireObject(format.headerAliases, `${where}.headerAliases`, true);
    Object.entries(format.headerAliases || {}).forEach(([header, aliases]) => requireStringArray(aliases, `${where}.headerAliases.${header}`));
    requireObject(format.destinationHeaders, `${where}.destinationHeaders`, true);
    Object.values(format.destinationHeaders || {}).forEach((header) => requireString(header, `${where}.destinationHeaders value`));
    requirePattern(format.mediumIdPattern, `${where}.mediumIdPattern`);
    requireNullableString(format.trailingRowPolicy, `${where}.trailingRowPolicy`);
    requirePattern(format.trailingRowStartPattern, `${where}.trailingRowStartPattern`);
    requireNullableString(format.version, `${where}.version`);
  });
  requireUnique(data.sourceFormats.map((format) => format.sourceFormatId), "sourceFormatId");
  const formatIds = new Set(data.sourceFormats.map((format) => format.sourceFormatId));

  data.detectionRules.forEach((rule, index) => {
    const where = `detectionRules[${index}]`;
    requireObject(rule, where);
    if (!formatIds.has(rule.sourceFormatId)) fail(`${where}.sourceFormatId is not a registered source format: ${rule.sourceFormatId}`);
    if (!evidenceTypes.includes(rule.evidenceType)) fail(`${where}.evidenceType must be one of ${evidenceTypes.join(", ")}`);
    requireString(rule.evidenceValue, `${where}.evidenceValue`);
    if (typeof rule.enabled !== "boolean") fail(`${where}.enabled must be true or false`);
    if (rule.legacyMigrationSkip !== undefined && typeof rule.legacyMigrationSkip !== "boolean") fail(`${where}.legacyMigrationSkip must be true or false`);
  });
  return data;
}

export function generateInstallationConfig() {
  if (!fs.existsSync(localPath)) {
    throw new Error("installation config: copy config/installation.example.json to config/installation.local.json");
  }
  const data = validateInstallationConfig(JSON.parse(fs.readFileSync(localPath, "utf8")));
  fs.writeFileSync(generatedPath, `var BT_INSTALLATION_CONFIG = ${JSON.stringify(data, null, 2)};\n`, "utf8");
  return generatedPath;
}

if (import.meta.url === pathToFileURL(process.argv[1]).href) {
  try {
    console.log(`Wrote ${path.relative(root, generateInstallationConfig()).replaceAll("\\", "/")}`);
  } catch (error) {
    console.error(error.message);
    process.exit(1);
  }
}
