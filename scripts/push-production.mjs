import assert from "node:assert/strict";
import path from "node:path";
import { createBuildMarker } from "./build-marker.mjs";
import { generateInstallationConfig } from "./generate-installation-config.mjs";
import { loadAndValidateProductionTarget } from "./production-target.mjs";
import { runClasp, runClaspJson, verifyAuthorizedUser } from "./clasp-runner.mjs";

const projectArgs = ["--project", path.resolve(process.cwd(), ".clasp.production.json")];
const target = loadAndValidateProductionTarget();
verifyAuthorizedUser(target);
generateInstallationConfig();
const buildId = createBuildMarker("PRODUCTION");
const status = runClaspJson(target.claspUser, [...projectArgs, "show-file-status"]);
const files = status.filesToPush.map((file) => (path.isAbsolute(file) ? path.relative(process.cwd(), file) : file).replaceAll("\\", "/"));
assert.ok(files.includes("appsscript.json"), "manifest is missing from clasp push set");
assert.ok(files.includes("src/GeneratedBuild.gs"), "generated build marker is missing from clasp push set");
assert.ok(files.includes("src/GeneratedInstallationConfig.gs"), "generated installation config is missing from clasp push set");
for (const file of files) assert.ok(file === "appsscript.json" || /^src\/.+\.gs$/.test(file), `unexpected file in clasp push set: ${file}`);
runClasp(["--user", target.claspUser, ...projectArgs, "push", "--force"], { inherit: true });
console.log(JSON.stringify({ status: "UPLOAD_ONLY", environment: "PRODUCTION", targetValidated: true,
  authorizedAccountValidated: true, buildId, pushedFiles: files.length, remoteExecutionVerified: false }, null, 2));
