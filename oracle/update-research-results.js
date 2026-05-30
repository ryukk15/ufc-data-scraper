#!/usr/bin/env node

const { spawnSync } = require("node:child_process");
const path = require("node:path");

const args = new Set(process.argv.slice(2));
const syncOnly = args.has("--sync-only");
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

  if (!syncOnly) {
    runStep("1/2 Generate AI research results", "node", [
      path.join(oracleRoot, "generate-research-ai-results.js"),
    ]);
  } else {
    console.log("[MODE] --sync-only enabled. Skipping AI generation.");
  }

  runStep(syncOnly ? "1/1 Sync saved research JSON to frontend" : "2/2 Sync saved research JSON to frontend", "node", [
    path.join(oracleRoot, "sync-research-ai-result.js"),
  ]);

  console.log("");
  console.log("=".repeat(72));
  console.log("[OK] OCTANT research results workflow complete.");
  console.log("=".repeat(72));
  console.log("Refresh the frontend to see the latest saved AI research result.");
  console.log("After the event is final, run node oracle/report-research-grades.js separately.");
}

main();
