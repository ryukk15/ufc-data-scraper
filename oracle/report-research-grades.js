#!/usr/bin/env node

const fs = require("node:fs");
const path = require("node:path");
const { createRequire } = require("node:module");

const SCRAPER_ROOT = path.resolve(__dirname, "..");
const OCTANT_ROOT = path.resolve(SCRAPER_ROOT, "..");
const WEB_ROOT = path.join(OCTANT_ROOT, "octant-web");
const requireFromWeb = createRequire(path.join(WEB_ROOT, "package.json"));
const XLSX = requireFromWeb("xlsx");
const ts = requireFromWeb("typescript");
const RESEARCH_JSON_PATH = path.join(WEB_ROOT, "src", "data", "research_ai_result", "active-research-angles.json");
const OCTANT_DATA_HUB_PATH = path.join(SCRAPER_ROOT, "output", "octant_data_hub.xlsx");
const OUTPUT_DIR = path.join(OCTANT_ROOT, "RESEARCH-RESULT");

const STATUS_PRIORITY = {
  "strong research": 5,
  lean: 4,
  watchlist: 3,
  "longshot sprinkle": 2,
  pass: 1,
};

function text(value) {
  return value === null || value === undefined ? "" : String(value).trim();
}

function numberValue(value) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : 0;
}

function normalizeName(value = "") {
  return String(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function splitFightName(value = "") {
  return normalizeName(value)
    .replace(/\b(?:vs|v|versus)\b/g, " vs ")
    .split(/\s+vs\s+/)
    .map((part) => part.trim())
    .filter(Boolean);
}

function fightKey(value = "") {
  return splitFightName(value).sort().join(" vs ");
}

function fightNamesMatch(aiFightName, resultFight) {
  const aiKey = fightKey(aiFightName);
  const resultKey = fightKey(`${resultFight.fighterA} vs ${resultFight.fighterB}`);
  return Boolean(aiKey && resultKey && aiKey === resultKey);
}

function statusPriority(value) {
  return STATUS_PRIORITY[text(value).toLowerCase()] ?? 0;
}

function hasValidAmericanOdds(value) {
  return /^[+-]\d+$/.test(text(value));
}

function hasListedValue(value) {
  const clean = text(value).toLowerCase();
  return Boolean(clean && clean !== "not listed" && clean !== "manual review");
}

function hasListedUnit(value) {
  return value !== null && value !== undefined && Number(value) > 0;
}

function sortAngles(angles) {
  return [...angles].sort((first, second) => {
    const confidenceGap = numberValue(second.confidence) - numberValue(first.confidence);
    if (confidenceGap !== 0) return confidenceGap;

    const statusGap = statusPriority(second.status) - statusPriority(first.status);
    if (statusGap !== 0) return statusGap;

    const oddsGap = Number(hasValidAmericanOdds(second.odds)) - Number(hasValidAmericanOdds(first.odds));
    if (oddsGap !== 0) return oddsGap;

    const sportsbookGap = Number(hasListedValue(second.sportsbook)) - Number(hasListedValue(first.sportsbook));
    if (sportsbookGap !== 0) return sportsbookGap;

    return Number(hasListedUnit(second.unitSize)) - Number(hasListedUnit(first.unitSize));
  });
}

function gradeLabel(result) {
  if (result === "won") return "HIT";
  if (result === "lost") return "MISS";
  if (result === "push") return "PUSH";
  if (result === "pending") return "PENDING";
  return "NEEDS REVIEW";
}

function readJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, "utf-8"));
}

function getSheetRows(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) return [];
  return XLSX.utils.sheet_to_json(sheet, { defval: "" });
}

function loadFightResults() {
  const workbook = XLSX.readFile(OCTANT_DATA_HUB_PATH, { cellDates: true });
  const fights = getSheetRows(workbook, "fights");
  const results = getSheetRows(workbook, "fight_results");
  const resultByFightId = new Map(results.map((row) => [text(row.fight_id), row]));

  return fights.map((fight) => {
    const result = resultByFightId.get(text(fight.fight_id)) ?? {};
    const cardPosition = text(fight.card_position);

    return {
      fightId: text(fight.fight_id),
      fightName: `${text(fight.fighter_a)} vs ${text(fight.fighter_b)}`,
      fighterA: text(fight.fighter_a),
      fighterB: text(fight.fighter_b),
      cardPosition,
      fightResult: {
        winner: text(result.winner),
        loser: text(result.loser),
        resultMethod: text(result.result_method),
        resultDetail: text(result.result_detail),
        roundEnded: text(result.round_ended),
        timeEnded: text(result.time_ended),
        status: text(result.is_completed).toLowerCase() === "yes" ? "final" : text(result.is_live).toLowerCase() === "yes" ? "live" : "scheduled",
        scheduledRounds: cardPosition === "Main Event" ? 5 : 3,
      },
      fightContext: {
        fighterAName: text(fight.fighter_a),
        fighterBName: text(fight.fighter_b),
      },
    };
  });
}

function loadEventMeta(fallbackEventName) {
  const workbook = XLSX.readFile(OCTANT_DATA_HUB_PATH, { cellDates: true });
  const events = getSheetRows(workbook, "events");
  const fallback = {
    eventName: fallbackEventName,
    eventDate: new Date().toISOString().slice(0, 10),
  };

  if (!events.length) {
    return fallback;
  }

  const normalizedFallback = normalizeName(fallbackEventName);
  const exact = events.find((event) => normalizeName(text(event.event_name)) === normalizedFallback);
  const selected = exact || events[0];

  return {
    eventName: text(selected.event_name) || fallbackEventName,
    eventDate: text(selected.event_date) || fallback.eventDate,
  };
}

function loadBetGrading() {
  const filePath = path.join(WEB_ROOT, "src", "lib", "betGrading.ts");
  const source = fs.readFileSync(filePath, "utf-8");
  const transpiled = ts.transpileModule(source, {
    compilerOptions: {
      module: ts.ModuleKind.CommonJS,
      target: ts.ScriptTarget.ES2020,
      esModuleInterop: true,
      importsNotUsedAsValues: ts.ImportsNotUsedAsValues.Remove,
    },
  }).outputText;
  const module = { exports: {} };
  const localRequire = (request) => {
    if (request.startsWith("@/")) {
      return {};
    }
    return require(request);
  };

  new Function("exports", "require", "module", "__filename", "__dirname", transpiled)(
    module.exports,
    localRequire,
    module,
    filePath,
    path.dirname(filePath),
  );

  return module.exports;
}

function increment(summary, grade) {
  if (grade.result === "won") summary.hits += 1;
  else if (grade.result === "lost") summary.misses += 1;
  else if (grade.result === "push") summary.pushes += 1;
  else if (grade.result === "pending") summary.pending += 1;
  else summary.needsReview += 1;
}

function recordLine(summary) {
  const resolved = summary.hits + summary.misses;
  return `${summary.hits}/${resolved} resolved`;
}

function summarizeAngles(fights, gradeResearchAngle) {
  const resultFights = loadFightResults();
  const officialSummary = { hits: 0, misses: 0, pushes: 0, needsReview: 0, pending: 0, total: 0 };
  const allSummary = { hits: 0, misses: 0, pushes: 0, needsReview: 0, pending: 0, total: 0 };
  const breakdown = [];
  const needsReview = [];

  for (const fight of fights) {
    const aiResult = fight.aiResult?.data ?? fight.aiResult ?? {};
    const angles = sortAngles(Array.isArray(aiResult.researchAngles) ? aiResult.researchAngles : []);
    const officialPick = angles[0];
    const matchedFight = resultFights.find((row) => fightNamesMatch(text(fight.fight || aiResult.fight), row));
    const fightContext = matchedFight?.fightContext ?? contextFromFightName(text(fight.fight || aiResult.fight));
    const fightResult = matchedFight?.fightResult ?? { status: "scheduled" };
    const gradedAngles = angles.map((angle) => {
      const grade = gradeResearchAngle(angle, fightResult, fightContext);
      allSummary.total += 1;
      increment(allSummary, grade);

      if (grade.result === "needs_review") {
        needsReview.push({
          fight: text(fight.fight || aiResult.fight),
          title: text(angle.title),
          reason: grade.reason,
        });
      }

      return { angle, grade };
    });
    const officialGrade = officialPick ? gradeResearchAngle(officialPick, fightResult, fightContext) : null;

    if (officialPick && officialGrade) {
      officialSummary.total += 1;
      increment(officialSummary, officialGrade);
    }

    breakdown.push({
      fight: text(fight.fight || aiResult.fight),
      matchedFight: matchedFight?.fightName ?? "",
      officialPick,
      officialGrade,
      angles: gradedAngles,
    });
  }

  return { officialSummary, allSummary, breakdown, needsReview };
}

function contextFromFightName(fightName) {
  const [fighterAName = "Fighter A", fighterBName = "Fighter B"] = text(fightName).split(/\s+vs\.?\s+/i);
  return {
    fighterAName: text(fighterAName),
    fighterBName: text(fighterBName),
  };
}

function printReport(event, eventDate, report) {
  const generated = new Date().toISOString();

  console.log("=".repeat(58));
  console.log("OCTANT RESEARCH GRADE REPORT");
  console.log("=".repeat(58));
  console.log(`Event: ${event}`);
  console.log(`Event Date: ${eventDate}`);
  console.log(`Generated: ${generated}`);
  console.log("");
  console.log("OFFICIAL PICKS");
  console.log(`Record: ${recordLine(report.officialSummary)}`);
  console.log(`Total official picks: ${report.officialSummary.total}`);
  console.log(`Hits: ${report.officialSummary.hits}`);
  console.log(`Misses: ${report.officialSummary.misses}`);
  console.log(`Needs Review: ${report.officialSummary.needsReview}`);
  console.log(`Pending: ${report.officialSummary.pending}`);
  console.log(`Pushes: ${report.officialSummary.pushes}`);
  console.log("");
  console.log("ALL RESEARCH ANGLES");
  console.log(`Record: ${recordLine(report.allSummary)}`);
  console.log(`Hits: ${report.allSummary.hits}`);
  console.log(`Misses: ${report.allSummary.misses}`);
  console.log(`Needs Review: ${report.allSummary.needsReview}`);
  console.log(`Pending: ${report.allSummary.pending}`);
  console.log(`Pushes: ${report.allSummary.pushes}`);
  console.log(`Total Angles: ${report.allSummary.total}`);
  console.log("");
  console.log("FIGHT BREAKDOWN");

  for (const fight of report.breakdown) {
    const officialLabel = fight.officialGrade ? gradeLabel(fight.officialGrade.result) : "NO PICK";
    console.log(`[${officialLabel}] ${fight.fight}`);

    if (fight.officialPick && fight.officialGrade) {
      console.log(
        `Official: ${fight.officialPick.title} | ${numberValue(fight.officialPick.confidence)}/10 | ${officialLabel}`,
      );
      console.log(`Reason: ${fight.officialGrade.reason}`);
    } else {
      console.log("Official: No research angle found.");
    }

    console.log("");
    for (const row of fight.angles) {
      console.log(
        `  [${gradeLabel(row.grade.result)}] ${row.angle.title} | ${numberValue(row.angle.confidence)}/10 | ${text(row.angle.market) || "Not listed"} | ${text(row.angle.odds) || "Not listed"}`,
      );
    }
    console.log("");
  }

  if (report.needsReview.length) {
    console.log("NEEDS REVIEW");
    for (const item of report.needsReview) {
      console.log(`- ${item.fight} | ${item.title}: ${item.reason}`);
    }
    console.log("");
  }
}

function markdownReport(event, eventDate, report) {
  const lines = [
    `# OCTANT Research Grade Report`,
    "",
    `Generated: ${new Date().toISOString()}`,
    `Event: ${event}`,
    `Event Date: ${eventDate}`,
    "",
    "## Official Picks",
    "",
    `- Record: ${recordLine(report.officialSummary)}`,
    `- Total official picks: ${report.officialSummary.total}`,
    `- Hits: ${report.officialSummary.hits}`,
    `- Misses: ${report.officialSummary.misses}`,
    `- Needs Review: ${report.officialSummary.needsReview}`,
    `- Pending: ${report.officialSummary.pending}`,
    `- Pushes: ${report.officialSummary.pushes}`,
    "",
    "## All Research Angles",
    "",
    `- Record: ${recordLine(report.allSummary)}`,
    `- Hits: ${report.allSummary.hits}`,
    `- Misses: ${report.allSummary.misses}`,
    `- Needs Review: ${report.allSummary.needsReview}`,
    `- Pending: ${report.allSummary.pending}`,
    `- Pushes: ${report.allSummary.pushes}`,
    `- Total Angles: ${report.allSummary.total}`,
    "",
    "## Fight Breakdown",
    "",
  ];

  for (const fight of report.breakdown) {
    const officialLabel = fight.officialGrade ? gradeLabel(fight.officialGrade.result) : "NO PICK";
    lines.push(`### [${officialLabel}] ${fight.fight}`, "");
    if (fight.officialPick && fight.officialGrade) {
      lines.push(`Official: ${fight.officialPick.title} | ${numberValue(fight.officialPick.confidence)}/10 | ${officialLabel}`);
      lines.push(`Reason: ${fight.officialGrade.reason}`, "");
    }
    for (const row of fight.angles) {
      lines.push(`- [${gradeLabel(row.grade.result)}] ${row.angle.title} | ${numberValue(row.angle.confidence)}/10 | ${text(row.angle.market) || "Not listed"} | ${text(row.angle.odds) || "Not listed"}`);
    }
    lines.push("");
  }

  if (report.needsReview.length) {
    lines.push("## Needs Review", "");
    for (const item of report.needsReview) {
      lines.push(`- ${item.fight} | ${item.title}: ${item.reason}`);
    }
  }

  return lines.join("\n");
}

function slugify(value) {
  return text(value).toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "") || "event";
}

function writeReportFiles(event, eventDate, report) {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  const slug = slugify(`${event}-${eventDate}`);
  const mdPath = path.join(OUTPUT_DIR, `${slug}-grade-report.md`);

  try {
    fs.writeFileSync(mdPath, markdownReport(event, eventDate, report));
    console.log(`[OK] Saved MD report: ${mdPath}`);
  } catch (error) {
    console.log(`[WARN] Terminal report completed, but the Markdown report file could not be saved: ${error.message}`);
    console.log(`[WARN] Target folder: ${OUTPUT_DIR}`);
  }
}

function main() {
  if (!fs.existsSync(RESEARCH_JSON_PATH)) {
    console.error(`[ERROR] Missing research JSON: ${RESEARCH_JSON_PATH}`);
    process.exit(1);
  }

  if (!fs.existsSync(OCTANT_DATA_HUB_PATH)) {
    console.error(`[ERROR] Missing OCTANT data hub: ${OCTANT_DATA_HUB_PATH}`);
    process.exit(1);
  }

  const researchData = readJson(RESEARCH_JSON_PATH);
  const event = text(researchData.event) || "Unknown Event";
  const eventMeta = loadEventMeta(event);
  const reportEventName = event || eventMeta.eventName;
  const reportEventDate = eventMeta.eventDate;
  const fights = Array.isArray(researchData.fights) ? researchData.fights : [];
  const { gradeResearchAngle } = loadBetGrading();

  if (typeof gradeResearchAngle !== "function") {
    console.error("[ERROR] Could not load gradeResearchAngle from src/lib/betGrading.ts");
    process.exit(1);
  }

  const report = summarizeAngles(fights, gradeResearchAngle);
  printReport(reportEventName, reportEventDate, report);
  writeReportFiles(reportEventName, reportEventDate, report);
}

main();
