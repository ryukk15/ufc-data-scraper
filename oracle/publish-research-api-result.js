#!/usr/bin/env node

const fs = require("node:fs");
const path = require("node:path");

const SCRAPER_ROOT = path.resolve(__dirname, "..");
const RESEARCH_OUTPUT_DIR = path.join(SCRAPER_ROOT, "output", "research-ai-result");
const ACTIVE_JSON_PATH = path.join(RESEARCH_OUTPUT_DIR, "active-research-angles.json");
const ACTIVE_MARKDOWN_PATH = path.join(RESEARCH_OUTPUT_DIR, "active-research-angles.md");

function fileStat(filePath) {
  try {
    return fs.statSync(filePath);
  } catch {
    return null;
  }
}

function isResearchAnglesFile(fileName, extension) {
  const normalized = fileName.toLowerCase();

  return (
    normalized.endsWith(extension) &&
    normalized.includes("research-angles") &&
    !normalized.startsWith("active-")
  );
}

function findNewestResearchFile(extension) {
  const outputDirStat = fileStat(RESEARCH_OUTPUT_DIR);

  if (!outputDirStat?.isDirectory()) {
    return null;
  }

  return fs
    .readdirSync(RESEARCH_OUTPUT_DIR)
    .filter((fileName) => isResearchAnglesFile(fileName, extension))
    .map((fileName) => {
      const fullPath = path.join(RESEARCH_OUTPUT_DIR, fileName);
      const stat = fileStat(fullPath);

      return stat?.isFile()
        ? {
            fileName,
            fullPath,
            mtimeMs: stat.mtimeMs,
          }
        : null;
    })
    .filter(Boolean)
    .sort((first, second) => second.mtimeMs - first.mtimeMs)[0] ?? null;
}

function main() {
  console.log("=".repeat(72));
  console.log("OCTANT Research Angles API Publisher");
  console.log("=".repeat(72));

  const newestJson = findNewestResearchFile(".json");

  if (!newestJson) {
    console.error(`[ERROR] No research angles JSON files found in ${RESEARCH_OUTPUT_DIR}`);
    process.exit(1);
  }

  fs.copyFileSync(newestJson.fullPath, ACTIVE_JSON_PATH);
  console.log("[OK] Active research JSON updated.");
  console.log(`     source: ${newestJson.fullPath}`);
  console.log(`     active: ${ACTIVE_JSON_PATH}`);

  const markdownBaseName = path.basename(newestJson.fileName, ".json");
  const matchingMarkdown = findNewestResearchFile(".md");
  const exactMarkdownPath = path.join(RESEARCH_OUTPUT_DIR, `${markdownBaseName}.md`);
  const exactMarkdownStat = fileStat(exactMarkdownPath);

  if (exactMarkdownStat?.isFile()) {
    fs.copyFileSync(exactMarkdownPath, ACTIVE_MARKDOWN_PATH);
    console.log("[OK] Active research markdown updated.");
    console.log(`     source: ${exactMarkdownPath}`);
    console.log(`     active: ${ACTIVE_MARKDOWN_PATH}`);
  } else if (matchingMarkdown) {
    fs.copyFileSync(matchingMarkdown.fullPath, ACTIVE_MARKDOWN_PATH);
    console.log("[OK] Active research markdown updated from newest markdown file.");
    console.log(`     source: ${matchingMarkdown.fullPath}`);
    console.log(`     active: ${ACTIVE_MARKDOWN_PATH}`);
  } else {
    console.log("[WARN] No research markdown review file found. JSON active file was still published.");
  }

  console.log("");
  console.log("API server should serve this file for:");
  console.log("GET /api/research-angles");
  console.log(`File: ${ACTIVE_JSON_PATH}`);
}

main();
