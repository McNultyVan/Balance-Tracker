import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { execFileSync } from "node:child_process";

const generatedPath = path.resolve("src", "GeneratedBuild.gs");

function walk(directory) {
  const files = [];
  for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
    const entryPath = path.join(directory, entry.name);
    if (entry.isDirectory()) files.push(...walk(entryPath));
    if (entry.isFile() && entryPath !== generatedPath) files.push(entryPath);
  }
  return files;
}

export function createBuildMarker(environment = "DEV") {
  if (!["DEV", "PRODUCTION"].includes(environment)) throw new Error("invalid build environment");
  const files = [path.resolve("appsscript.json"), ...walk(path.resolve("src"))].sort();
  const hash = crypto.createHash("sha256");
  for (const filePath of files) {
    hash.update(path.relative(process.cwd(), filePath).replaceAll("\\", "/"));
    hash.update("\0");
    hash.update(fs.readFileSync(filePath));
    hash.update("\0");
  }

  const revision = execFileSync("git", ["rev-parse", "--short=12", "HEAD"], { encoding: "utf8" }).trim();
  const buildId = `${revision}-${hash.digest("hex").slice(0, 16)}`;
  fs.writeFileSync(generatedPath, `var BT_BUILD_ID = ${JSON.stringify(buildId)};\nvar BT_BUILD_ENVIRONMENT = ${JSON.stringify(environment)};\n`, "utf8");
  return buildId;
}
