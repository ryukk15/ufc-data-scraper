#!/usr/bin/env node

const { spawnSync } = require("node:child_process");
const path = require("node:path");

const args = new Set(process.argv.slice(2));
const publishOnly = args.has("--publish-only");
const oracleRoot = __dirname;

function runStep(label, command, commandArgs) {
  console.log("");
  console.log("=".repeat(72));
  console.log(label);
  console.log("=".repeat(72));
  console.log(`[RUN] ${command} ${commandArgs.join(" ")}`);

  const result = spawnSync(command, commandArgs, {
    stdio: "inherit",
    shell: process.platform === "win32",
  });

  if (result.status !== 0) {
    console.error("");
    console.error(`[ERROR] ${label} failed.`);
    process.exit(result.status || 1);
  }
}

function main() {
  console.log("=".repeat(72));
  console.log("OCTANT Research Results Updater");
  console.log("=".repeat(72));

  if (!publishOnly) {
    runStep("1/2 Generate AI research results", "node", [
      path.join(oracleRoot, "generate-research-ai-results.js"),
    ]);
  } else {
    console.log("[MODE] --publish-only enabled. Skipping AI generation.");
  }

  runStep(publishOnly ? "1/1 Publish latest research JSON for API" : "2/2 Publish research JSON for API", "node", [
    path.join(oracleRoot, "publish-research-api-result.js"),
  ]);

  console.log("");
  console.log("=".repeat(72));
  console.log("[OK] OCTANT research results workflow complete.");
  console.log("=".repeat(72));
  console.log("The backend API can now serve output/research-ai-result/active-research-angles.json.");
  console.log("After the event is final, run node oracle/report-research-grades.js separately.");
}

main();
