import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";

const manifest = JSON.parse(fs.readFileSync("appsscript.json", "utf8"));
assert.equal(manifest.runtimeVersion, "V8");
assert.equal(manifest.timeZone, "Etc/UTC");
assert.equal(manifest.executionApi?.access, "MYSELF");

const allowedScopes = new Set([
  "https://www.googleapis.com/auth/spreadsheets",
  "https://www.googleapis.com/auth/drive",
  "https://www.googleapis.com/auth/script.container.ui"
]);
assert.deepEqual(new Set(manifest.oauthScopes), allowedScopes);

const ignore = fs.readFileSync(".claspignore", "utf8").trim().split(/\r?\n/);
assert.deepEqual(ignore, ["**/**", "!appsscript.json", "!src/**/*.gs"]);

const gitignore = fs.readFileSync(".gitignore", "utf8").split(/\r?\n/);
for (const localOnly of [".clasp.json", ".budget-tracker.local.json", ".clasp.production.json", ".budget-tracker.production.json", ".clasprc.json"]) {
  assert.ok(gitignore.includes(localOnly), `${localOnly} must be git-ignored`);
}

for (const activeDirectory of ["src", "tests", "scripts"]) {
  const stack = [activeDirectory];
  while (stack.length > 0) {
    const current = stack.pop();
    for (const entry of fs.readdirSync(current, { withFileTypes: true })) {
      const entryPath = path.join(current, entry.name);
      if (entry.isDirectory()) stack.push(entryPath);
      if (entry.isFile()) assert.notEqual(path.extname(entry.name), ".py", `active Python file: ${entryPath}`);
    }
  }
}

console.log("Manifest, scopes, and clasp upload allowlist are valid.");
