const fs = require("fs");
const path = require("path");

const scraperRoot = path.resolve(__dirname, "..");
const octantRoot = path.resolve(scraperRoot, "..");
const webRoot = path.join(octantRoot, "octant-web");
const frontendDataDir = path.join(webRoot, "src", "data", "research_ai_result");
const activeFrontendFile = path.join(frontendDataDir, "active-research-angles.json");
const activeFrontendMarkdownFile = path.join(frontendDataDir, "active-research-angles.md");

const sourceDirs = [
  path.join(octantRoot, "output", "research_ai_result"),
  path.join(scraperRoot, "output", "research-ai-result"),
];

function fileStat(filePath) {
  try {
    return fs.statSync(filePath);
  } catch {
    return null;
  }
}

function ensureDir(dirPath) {
  fs.mkdirSync(dirPath, { recursive: true });
}

function isResearchAnglesFile(fileName, extension) {
  const normalized = fileName.toLowerCase();
  return normalized.endsWith(extension) && normalized.includes("research-angles");
}

function findResearchFiles(extension) {
  const files = [];

  for (const sourceDir of sourceDirs) {
    const stat = fileStat(sourceDir);

    if (!stat?.isDirectory()) {
      continue;
    }

    const sourceFiles = fs
      .readdirSync(sourceDir)
      .filter((fileName) => isResearchAnglesFile(fileName, extension))
      .map((fileName) => {
        const fullPath = path.join(sourceDir, fileName);
        const sourceStat = fileStat(fullPath);

        return sourceStat?.isFile()
          ? {
              fileName,
              fullPath,
              sourceDir,
              mtimeMs: sourceStat.mtimeMs,
            }
          : null;
      })
      .filter(Boolean);

    files.push(...sourceFiles);
  }

  return files.sort((a, b) => b.mtimeMs - a.mtimeMs);
}

function findMatchingMarkdownFile(jsonFile, markdownFiles) {
  const jsonBaseName = path.basename(jsonFile.fileName, ".json");

  return markdownFiles.find(
    (markdownFile) =>
      markdownFile.sourceDir === jsonFile.sourceDir &&
      path.basename(markdownFile.fileName, ".md") === jsonBaseName,
  ) || markdownFiles.find(
    (markdownFile) => path.basename(markdownFile.fileName, ".md") === jsonBaseName,
  );
}

function copyFile(sourcePath, destinationPath) {
  fs.copyFileSync(sourcePath, destinationPath);
}

function main() {
  console.log("=".repeat(66));
  console.log("OCTANT Research AI Result Sync");
  console.log("=".repeat(66));

  const jsonFiles = findResearchFiles(".json");
  const markdownFiles = findResearchFiles(".md");

  if (!jsonFiles.length) {
    console.error("[ERROR] No .json files found in research AI result folders.");
    console.error("[INFO] Checked:");
    sourceDirs.forEach((dir) => console.error(`- ${dir}`));
    process.exitCode = 1;
    return;
  }

  ensureDir(frontendDataDir);

  console.log(`[OK] Found ${jsonFiles.length} research JSON file(s).`);
  console.log(`[OK] Found ${markdownFiles.length} research markdown file(s).`);
  console.log(`[INFO] Frontend data folder: ${frontendDataDir}`);

  for (const jsonFile of jsonFiles) {
    const destinationPath = path.join(frontendDataDir, jsonFile.fileName);
    copyFile(jsonFile.fullPath, destinationPath);
    console.log(`[OK] Copied ${jsonFile.fileName}`);
    console.log(`     from: ${jsonFile.sourceDir}`);
    console.log(`     to:   ${destinationPath}`);
  }

  const newestFile = jsonFiles[0];
  copyFile(newestFile.fullPath, activeFrontendFile);
  const matchingMarkdownFile = findMatchingMarkdownFile(newestFile, markdownFiles);

  for (const markdownFile of markdownFiles) {
    const destinationPath = path.join(frontendDataDir, markdownFile.fileName);
    copyFile(markdownFile.fullPath, destinationPath);
    console.log(`[OK] Copied ${markdownFile.fileName}`);
    console.log(`     from: ${markdownFile.sourceDir}`);
    console.log(`     to:   ${destinationPath}`);
  }

  if (matchingMarkdownFile) {
    copyFile(matchingMarkdownFile.fullPath, activeFrontendMarkdownFile);
  }

  console.log("[OK] Active frontend research file updated.");
  console.log(`     active: ${activeFrontendFile}`);
  console.log(`     source: ${newestFile.fullPath}`);
  if (matchingMarkdownFile) {
    console.log("[OK] Active frontend research markdown updated.");
    console.log(`     active: ${activeFrontendMarkdownFile}`);
    console.log(`     source: ${matchingMarkdownFile.fullPath}`);
  } else {
    console.log("[WARN] No matching markdown review file found for the active JSON.");
  }
  console.log("");
  console.log("Next step:");
  console.log("Refresh the Fight Scan page, or restart npm run dev if the app does not pick up the JSON change.");
}

main();
