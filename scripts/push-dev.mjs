import assert from "node:assert/strict";
import path from "node:path";
import { createBuildMarker } from "./build-marker.mjs";
import { generateInstallationConfig } from "./generate-installation-config.mjs";
import { loadAndValidateDevTarget } from "./dev-target.mjs";
import { runClasp, runClaspJson, verifyAuthorizedUser } from "./clasp-runner.mjs";

function normalizePushPath(filePath) {
  const relative = path.isAbsolute(filePath) ? path.relative(process.cwd(), filePath) : filePath;
  return relative.replaceAll("\\", "/");
}

function validatePushFiles(status) {
  const files = status.filesToPush.map(normalizePushPath);
  assert.ok(files.includes("appsscript.json"), "manifest is missing from clasp push set");
  assert.ok(files.includes("src/GeneratedBuild.gs"), "generated build marker is missing from clasp push set");
  assert.ok(files.includes("src/GeneratedInstallationConfig.gs"), "generated installation config is missing from clasp push set");
  for (const file of files) {
    assert.ok(
      file === "appsscript.json" || /^src\/.+\.gs$/.test(file),
      `unexpected file in clasp push set: ${file}`
    );
  }
  return files;
}

const manualOnly = process.argv.includes("--manual");
const target = loadAndValidateDevTarget({ requireCloudProject: !manualOnly });
verifyAuthorizedUser(target);
generateInstallationConfig();
const buildId = createBuildMarker("DEV");
const fileStatus = runClaspJson(target.claspUser, ["show-file-status"]);
const files = validatePushFiles(fileStatus);

runClasp(["--user", target.claspUser, "push", "--force"], { inherit: true });
if (manualOnly) {
  console.log(JSON.stringify({ status: "UPLOAD_ONLY", buildId, pushedFiles: files.length, remoteExecutionVerified: false }, null, 2));
  process.exit(0);
}
const verification = runClaspJson(target.claspUser, ["run-function", "btBuildInfo"]);
if (verification.error) throw new Error(`btBuildInfo failed: ${JSON.stringify(verification.error)}`);
assert.equal(verification.response?.buildId, buildId, "remote build ID does not match pushed content");
assert.equal(verification.response?.environment, "DEV", "remote script is not configured as DEV");

console.log(JSON.stringify({ status: "PASS", buildId, pushedFiles: files.length }, null, 2));
