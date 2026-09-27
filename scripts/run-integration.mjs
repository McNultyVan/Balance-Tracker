import assert from "node:assert/strict";
import { loadAndValidateDevTarget } from "./dev-target.mjs";
import { runClaspJson, verifyAuthorizedUser } from "./clasp-runner.mjs";

const target = loadAndValidateDevTarget();
verifyAuthorizedUser(target);

const build = runClaspJson(target.claspUser, ["run-function", "btBuildInfo"]);
if (build.error) throw new Error(`btBuildInfo failed: ${JSON.stringify(build.error)}`);
assert.equal(build.response?.environment, "DEV", "remote script is not configured as DEV");

const result = runClaspJson(target.claspUser, ["run-function", "btIntegrationRunReadOnly"]);
if (result.error) throw new Error(`DEV integration failed: ${JSON.stringify(result.error)}`);
assert.equal(result.response?.environment, "DEV");
assert.equal(result.response?.requiredLedgerCount, 10);
assert.deepEqual(result.response?.missingRequiredLedgers, []);

const capability = runClaspJson(target.claspUser, ["run-function", "btIntegrationCapabilitySpike"]);
if (capability.error) throw new Error(`DEV capability spike failed: ${JSON.stringify(capability.error)}`);
assert.equal(capability.response?.status, "PASS");
assert.equal(capability.response?.workbookCopy, true);

const setupAudit = runClaspJson(target.claspUser, ["run-function", "btIntegrationSetupAndAudit"]);
if (setupAudit.error) throw new Error(`DEV setup/audit failed: ${JSON.stringify(setupAudit.error)}`);
assert.equal(setupAudit.response?.status, "PASS");
assert.equal(setupAudit.response?.setup, "READY");

console.log(JSON.stringify({ status: "PASS", buildId: build.response.buildId, result: result.response, capability: capability.response, setupAudit: setupAudit.response }, null, 2));
