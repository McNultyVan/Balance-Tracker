import { spawnSync } from "node:child_process";
import path from "node:path";

const claspEntrypoint = path.resolve(
  "node_modules",
  "@google",
  "clasp",
  "build",
  "src",
  "index.js"
);

export function runClasp(args, options = {}) {
  const result = spawnSync(process.execPath, [claspEntrypoint, ...args], {
    cwd: process.cwd(),
    encoding: "utf8",
    stdio: options.inherit ? "inherit" : "pipe",
    shell: false
  });

  if (result.error) throw result.error;
  if (result.status !== 0) {
    const details = [result.stdout, result.stderr].filter(Boolean).join("\n").trim();
    throw new Error(`clasp ${args.join(" ")} failed (${result.status})${details ? `:\n${details}` : ""}`);
  }

  return options.inherit ? null : result.stdout.trim();
}

export function runClaspJson(user, commandArgs) {
  const output = runClasp(["--json", "--user", user, ...commandArgs]);
  return JSON.parse(output);
}

export function verifyAuthorizedUser(target) {
  const authorization = runClaspJson(target.claspUser, ["show-authorized-user"]);
  if (!authorization.loggedIn) throw new Error("CLASP_USER_NOT_AUTHORIZED");
  if (authorization.email !== target.expectedGoogleAccount) {
    throw new Error("AUTHORIZED_GOOGLE_ACCOUNT_MISMATCH");
  }
  return authorization;
}
