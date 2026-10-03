#!/usr/bin/env node

const fs = require("node:fs/promises");
const path = require("node:path");

const SCRAPER_ROOT = path.resolve(__dirname, "..");
const OCTANT_ROOT = path.resolve(SCRAPER_ROOT, "..");
const ENV_PATH = path.join(SCRAPER_ROOT, ".env");
const OUTPUT_DIR = process.env.RESEARCH_OUTPUT_DIR || path.join(SCRAPER_ROOT, "output", "research-ai-result");

function log(message) {
  console.log(message);
}

function readEnvFile(text) {
  const env = {};
  for (const rawLine of text.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) continue;
    const match = line.match(/^([A-Za-z_][A-Za-z0-9_]*)=(.*)$/);
    if (!match) continue;
    const [, key, rawValue] = match;
    env[key] = rawValue.replace(/^["']|["']$/g, "").trim();
  }
  return env;
}

async function loadEnv() {
  const text = await fs.readFile(ENV_PATH, "utf-8");
  const fileEnv = readEnvFile(text);
  return {
    ...fileEnv,
    ...process.env,
  };
}

function slugify(value) {
  return value
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
}

function inferEventName(markdownText, sourcePath) {
  const eventSection = markdownText.match(/###\s+Event[\s\S]{0,240}?\*\*(UFC[^*\n]+)\*\*/i)?.[1];
  if (eventSection) return eventSection.replace(/\s+/g, " ").trim();

  const fromMarkdown = markdownText.match(/^#\s+(UFC[^\n]+?)(?:\s+Betting Notes|\s+Full Card.*)?\s*$/im)?.[1];
  if (fromMarkdown) return fromMarkdown.replace(/\s+/g, " ").trim();

  const fromPath = path.basename(sourcePath, path.extname(sourcePath)).match(/\bUFC\s+[A-Za-z]+\s+\d+\b/i)?.[0];
  if (fromPath) return fromPath.replace(/\s+/g, " ").trim();

  return path.basename(sourcePath, path.extname(sourcePath)).replace(/[-_]+/g, " ").replace(/\s+/g, " ").trim();
}

function splitFightName(fight) {
  const parts = cleanFightTitle(fight).split(/\s+vs\.?\s+/i).map((part) => part.trim()).filter(Boolean);
  return {
    fighterA: parts[0] || "Fighter A",
    fighterB: parts[1] || "Fighter B",
  };
}

function cleanFightTitle(value) {
  return value
    .replace(/\*\*/g, "")
    .replace(/\([^)]*[+-]\d+[^)]*\)/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function fightHeadingFromLine(line) {
  const numbered = line.match(/^\s*\d+[.)]\s+([\p{L} .’'-]+(?:\([+-]\d+\))?\s+vs\.?\s+[\p{L} .’'-]+(?:\([+-]\d+\))?)\s*$/iu);
  if (numbered) return cleanFightTitle(numbered[1]);
  const markdownHeading = line.match(/^#{2,4}\s+(.+?)\s*$/);
  if (markdownHeading && /\bvs\.?\b/i.test(markdownHeading[1])) {
    const heading = markdownHeading[1].trim();

    if (/^UFC\b/i.test(heading)) {
      return "";
    }

    return heading;
  }

  const boldHeading = line.match(/^\*\*(.+?\bvs\.?\b.+?)\*\*\s*$/i);
  if (boldHeading && !/^best bet/i.test(boldHeading[1]) && !/^pick/i.test(boldHeading[1])) {
    const heading = boldHeading[1].trim();

    if (/^UFC\b/i.test(heading)) {
      return "";
    }

    return heading;
  }

  return "";
}

function isGlobalResearchSectionHeading(line) {
  const topLevelHeading = line.match(/^#\s+(.+?)\s*$/);
  if (topLevelHeading) return true;

  const sectionHeading = line.match(/^##\s+(.+?)\s*$/);
  if (!sectionHeading) return false;

  return /^(final card|straight pick|props and parlays|best bets|confidence ratings|long shot props)\b/i.test(
    sectionHeading[1].trim(),
  );
}

function normalizeFightKey(fight) {
  const { fighterA, fighterB } = splitFightName(fight);
  return [fighterA, fighterB]
    .map(normalizePersonKey)
    .sort()
    .join(" vs ");
}

function normalizePersonKey(name) {
  return String(name || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim()
    .split(/\s+/)
    .filter(Boolean)
    .sort()
    .join(" ");
}

function normalizeBookKey(value) {
  return String(value || "").toLowerCase().replace(/[^a-z0-9]+/g, "");
}

function isUsableOdds(value) {
  const text = String(value || "").trim().toUpperCase();
  return Boolean(text) && text !== "TBD" && text !== "N/A" && text !== "NO ODDS" && text !== "-100000";
}

async function loadSportsbookLines(env) {
  const oddsPath = env.RESEARCH_ODDS_JSON_PATH;
  if (!oddsPath) {
    log("[WARN] RESEARCH_ODDS_JSON_PATH not set. Oracle payloads will not include sportsbook odds.");
    return [];
  }

  const resolvedOddsPath = path.isAbsolute(oddsPath)
    ? oddsPath
    : path.resolve(SCRAPER_ROOT, oddsPath);

  try {
    const raw = await fs.readFile(resolvedOddsPath, "utf-8");
    const parsed = JSON.parse(raw);
    const lines = Array.isArray(parsed.lines) ? parsed.lines : [];
    log(`[OK] Sportsbook odds context loaded: ${lines.length} rows`);
    return lines;
  } catch (error) {
    log(`[WARN] Sportsbook odds context could not be loaded: ${error.message}`);
    return [];
  }
}

function sportsbookLineMatchesFight(line, fight) {
  if (!line || typeof line !== "object") return false;
  const fightKey = normalizeFightKey(fight);

  if (line.fightName && normalizeFightKey(line.fightName) === fightKey) {
    return true;
  }

  const { fighterA, fighterB } = splitFightName(fight);
  const requested = [normalizePersonKey(fighterA), normalizePersonKey(fighterB)].sort().join(" vs ");
  const linePair = [normalizePersonKey(line.fighterName), normalizePersonKey(line.opponentName)].sort().join(" vs ");
  return requested === linePair;
}

function compactSportsbookLine(line) {
  return {
    sportsbook: line.sportsbook || "",
    marketType: line.marketType || "h2h",
    fighterName: line.fighterName || "",
    opponentName: line.opponentName || "",
    odds: line.odds || "TBD",
    fightName: line.fightName || "",
    eventName: line.eventName || "",
    eventId: line.eventId || "",
    fightId: line.fightId || "",
    matchStatus: line.matchStatus || "",
    lastUpdated: line.lastUpdated || "",
    source: line.source || "sportsbook_odds_hub.xlsx",
  };
}

function getSportsbookLinesForFight(allLines, fight) {
  const bookPriority = new Map([
    ["draftkings", 0],
    ["fanduel", 1],
    ["bet365", 2],
  ]);

  const matchedLines = allLines
    .filter((line) => sportsbookLineMatchesFight(line, fight))
    .map(compactSportsbookLine)
    .sort((a, b) => {
      const aPriority = bookPriority.get(normalizeBookKey(a.sportsbook)) ?? 50;
      const bPriority = bookPriority.get(normalizeBookKey(b.sportsbook)) ?? 50;
      if (aPriority !== bPriority) return aPriority - bPriority;
      if (a.fighterName !== b.fighterName) return a.fighterName.localeCompare(b.fighterName);
      return a.sportsbook.localeCompare(b.sportsbook);
    });

  const pricedLines = matchedLines.filter((line) => isUsableOdds(line.odds));
  return (pricedLines.length ? pricedLines : matchedLines).slice(0, 24);
}

function buildMarketContext(sportsbookLines) {
  const usableLines = sportsbookLines.filter((line) => isUsableOdds(line.odds));
  const availableBooks = [...new Set(sportsbookLines.map((line) => line.sportsbook).filter(Boolean))];
  const pricedBooks = [...new Set(usableLines.map((line) => line.sportsbook).filter(Boolean))];
  const preferredLine =
    usableLines.find((line) => normalizeBookKey(line.sportsbook) === "draftkings")
    || usableLines.find((line) => normalizeBookKey(line.sportsbook) === "fanduel")
    || usableLines[0]
    || null;

  return {
    source: "sportsbook_odds_hub.xlsx",
    preferredSportsbookOrder: ["DraftKings", "FanDuel", "Bet365"],
    availableBooks,
    pricedBooks,
    lineCount: sportsbookLines.length,
    pricedLineCount: usableLines.length,
    preferredLine,
  };
}

function parseFightSections(markdownText) {
  const lines = markdownText.split(/\r?\n/);
  const sectionsByKey = new Map();
  let current = null;

  function flush() {
    if (!current) return;
    const sectionText = current.lines.join("\n").trim();
    if (!sectionText) return;

    const existing = sectionsByKey.get(current.key);
    if (existing) {
      existing.sections.push(sectionText);
      existing.externalResearchText = existing.sections.join("\n\n");
    } else {
      sectionsByKey.set(current.key, {
        fight: current.fight,
        sections: [sectionText],
        externalResearchText: sectionText,
      });
    }
  }

  for (const line of lines) {
    const fightHeading = fightHeadingFromLine(line);

    if (fightHeading) {
      flush();
      current = {
        fight: cleanFightTitle(fightHeading),
        key: normalizeFightKey(fightHeading),
        lines: [line],
      };
      continue;
    }

    if (isGlobalResearchSectionHeading(line)) {
      flush();
      current = null;
      continue;
    }

    if (current) {
      current.lines.push(line);
    }
  }

  flush();

  return [...sectionsByKey.values()];
}

// ---------------------------------------------------------------------------
// Research angle sanitizer
// Normalises unitSize, odds, sportsbook, priceRead, and needsManualReview
// before any angle is saved to JSON or rendered to Markdown.
// ---------------------------------------------------------------------------

function impliedProbabilityPct(americanOdds) {
  const n = parseInt(americanOdds, 10);
  if (!Number.isFinite(n) || n === 0) return null;
  const prob = n < 0
    ? Math.abs(n) / (Math.abs(n) + 100)
    : 100 / (n + 100);
  return (prob * 100).toFixed(1);
}

function isValidAmericanOdds(raw) {
  return /^[+-]\d+$/.test(String(raw ?? "").trim());
}

function isDecimalOdds(raw) {
  // Plain number without +/- prefix: "5.5", "7.5", "3", "2.0"
  // These are European decimal odds leaking through from the AI.
  return /^\d+(\.\d+)?$/.test(String(raw ?? "").trim());
}

function sanitizeResearchAngle(angle) {
  const result = { ...angle };
  const extraFlags = [];

  // ── 1 & 2: unitSize ───────────────────────────────────────────────────────
  const rawUnit = result.unitSize;
  if (rawUnit === "" || rawUnit === undefined || rawUnit === null) {
    result.unitSize = null;
  } else {
    const parsed = parseFloat(String(rawUnit));
    if (!Number.isNaN(parsed) && parsed > 3) {
      result.unitSize = null;
      result.needsManualReview = true;
      extraFlags.push("Unit size unclear; manual review needed.");
    }
  }

  // ── 3, 5, 6: odds + priceRead ─────────────────────────────────────────────
  const oddsStr = String(result.odds ?? "").trim();

  if (isDecimalOdds(oddsStr)) {
    // Decimal format — not valid American odds; flag for review
    result.odds = "Manual Review";
    result.priceRead = "Odds not provided or unclear; implied probability cannot be calculated.";
    result.needsManualReview = true;
    extraFlags.push("Odds format unclear; manual review needed.");
  } else if (isValidAmericanOdds(oddsStr)) {
    // Valid American odds — rebuild priceRead from the correct formula
    const pct = impliedProbabilityPct(oddsStr);
    result.priceRead = pct !== null
      ? `${oddsStr} implies about a ${pct}% chance before sportsbook margin.`
      : "Odds not provided or unclear; implied probability cannot be calculated.";
  }
  // Otherwise ("Manual Review", "Not listed", empty) — leave odds and priceRead untouched

  // ── 4: sportsbook ─────────────────────────────────────────────────────────
  if (!result.sportsbook || String(result.sportsbook).trim() === "") {
    result.sportsbook = "Not listed";
  }

  // ── 7: needsManualReview catch-all ────────────────────────────────────────
  // Already set above where triggered; ensure it's false rather than undefined when clean.
  if (!result.needsManualReview) {
    result.needsManualReview = false;
  }

  // ── Merge extra risk flags ────────────────────────────────────────────────
  if (extraFlags.length > 0) {
    result.riskFlags = [
      ...(Array.isArray(result.riskFlags) ? result.riskFlags : []),
      ...extraFlags,
    ];
  }

  return result;
}

function normalizeAiResult(value, fallbackEvent, fallbackFight) {
  let data = value;
  for (let depth = 0; depth < 6; depth++) {
    if (typeof data === "string") {
      data = JSON.parse(data.replace(/^```(?:json)?\s*|\s*```$/g, ""));
      continue;
    }
    if (Array.isArray(data)) { data = data[0]; continue; }
    if (!data || typeof data !== "object") throw new Error("n8n returned no research object.");
    if (data.researchAngles || data.topLean) break;
    const wrapped = [data.data, data.output, data.result, data.json, data.payload].find(item => item !== undefined);
    if (wrapped === undefined) break;
    data = wrapped;
  }
  return {
    event: data?.event || fallbackEvent,
    fight: data?.fight || fallbackFight,
    topLean: typeof data?.topLean?.title === "string" && data.topLean.title.trim() ? data.topLean : undefined,
    researchAngles: Array.isArray(data?.researchAngles)
      ? data.researchAngles.filter(angle => typeof angle?.title === "string" && angle.title.trim()).map(sanitizeResearchAngle)
      : [],
  };
}

function buildPayload(event, fight, externalResearchText, sportsbookLines = []) {
  const { fighterA, fighterB } = splitFightName(fight);
  return {
    event,
    fight,
    octantFightData: {
      fighterA: {
        name: fighterA,
        profile: {},
        recentFormSignals: [],
        outcomeProfile: {},
        lastFiveFights: [],
      },
      fighterB: {
        name: fighterB,
        profile: {},
        recentFormSignals: [],
        outcomeProfile: {},
        lastFiveFights: [],
      },
      market: buildMarketContext(sportsbookLines),
      sportsbookLines,
    },
    externalResearchText,
  };
}

async function postToN8n(webhookUrl, payload) {
  const response = await fetch(webhookUrl, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    signal: AbortSignal.timeout(120_000),
    body: JSON.stringify(payload),
  });
  const text = await response.text();
  let body = {};
  try {
    body = text ? JSON.parse(text) : {};
  } catch {
    body = { error: "n8n returned invalid JSON", rawResponse: text.slice(0, 600) };
  }
  return { status: response.status, ok: response.ok, body };
}

function lineValue(angle, key) {
  const value = angle?.[key];
  if (value === undefined || value === null || value === "") return "";
  return String(value);
}

function renderMarkdownReview(event, createdAt, fights) {
  const lines = [`# ${event} Research AI Results`, "", `Generated: ${createdAt}`, ""];

  for (const fight of fights) {
    lines.push(`## ${fight.fight}`, "");

    if (fight.error) {
      lines.push("### Error", "", fight.error, "");
      continue;
    }

    const topLean = fight.aiResult?.topLean || {};
    lines.push("### Top Lean");
    lines.push(`- Title: ${lineValue(topLean, "title")}`);
    lines.push(`- Confidence: ${lineValue(topLean, "confidence")}`);
    lines.push(`- Status: ${lineValue(topLean, "status")}`);
    lines.push("");
    lines.push("### Research Angles");
    lines.push("");

    const angles = Array.isArray(fight.aiResult?.researchAngles) ? fight.aiResult.researchAngles : [];
    if (!angles.length) {
      lines.push("No research angles returned.", "");
      continue;
    }

    for (const angle of angles) {
      lines.push(`#### ${lineValue(angle, "title") || "Research Angle"}`);
      lines.push(`- Market: ${lineValue(angle, "market")}`);
      lines.push(`- Odds: ${lineValue(angle, "odds")}`);
      lines.push(`- Sportsbook: ${lineValue(angle, "sportsbook")}`);
      lines.push(`- Unit Size: ${lineValue(angle, "unitSize")}`);
      lines.push(`- Confidence: ${lineValue(angle, "confidence")}`);
      lines.push(`- Status: ${lineValue(angle, "status")}`);
      lines.push(`- Price Read: ${lineValue(angle, "priceRead")}`);
      lines.push("");
      lines.push("Summary:");
      lines.push(lineValue(angle, "summary") || "No summary returned.");
      lines.push("");
      lines.push("Data Support:");
      const dataSupport = Array.isArray(angle.dataSupport) ? angle.dataSupport : [];
      lines.push(...(dataSupport.length ? dataSupport : ["No data support returned."]).map((item) => `- ${item}`));
      lines.push("");
      lines.push("Risk Flags:");
      const riskFlags = Array.isArray(angle.riskFlags) ? angle.riskFlags : [];
      lines.push(...(riskFlags.length ? riskFlags : ["No risk flags returned."]).map((item) => `- ${item}`));
      lines.push("");
    }
  }

  return `${lines.join("\n").trim()}\n`;
}

async function main() {
  log("=".repeat(64));
  log("OCTANT Research Angles Offline Generator");
  log("=".repeat(64));

  let env;
  try {
    env = await loadEnv();
  } catch (error) {
    throw new Error(`Could not read ufc-stat-scraper/.env: ${error.message}`);
  }

  const researchPath = env.EVENT_RESEARCH_MD_PATH;
  const webhookUrl = env.N8N_RESEARCH_ANGLES_WEBHOOK_URL;

  if (!researchPath) {
    throw new Error("Missing EVENT_RESEARCH_MD_PATH in ufc-stat-scraper/.env");
  }
  if (!webhookUrl) {
    throw new Error("Missing N8N_RESEARCH_ANGLES_WEBHOOK_URL in ufc-stat-scraper/.env");
  }

  const resolvedResearchPath = path.isAbsolute(researchPath)
    ? researchPath
    : path.resolve(SCRAPER_ROOT, researchPath);
  const relativeResearchPath = path.relative(OCTANT_ROOT, resolvedResearchPath);

  log(`[1] Markdown path loaded: ${relativeResearchPath}`);
  let markdownText;
  try {
    markdownText = await fs.readFile(resolvedResearchPath, "utf-8");
  } catch (error) {
    throw new Error(`Markdown file does not exist or cannot be read: ${relativeResearchPath}`);
  }

  const event = env.RESEARCH_EVENT_NAME || inferEventName(markdownText, resolvedResearchPath);
  const sections = parseFightSections(markdownText);
  if (env.RESEARCH_EXPECTED_FIGHTS) {
    const expected = JSON.parse(env.RESEARCH_EXPECTED_FIGHTS);
    const identity = (fight) => cleanFightTitle(fight).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().split(/\s+vs\.?\s+/i).map(name => name.match(/[a-z0-9]+/g)?.sort().join(" ") || "").sort().join(" vs ");
    const unexpected = [];
    for (const section of sections) {
      const canonical = expected.find(fight => identity(fight) === identity(section.fight));
      if (canonical) section.fight = canonical;
      else unexpected.push(section);
    }
    if (unexpected.length) throw new Error(`Notes contain fights outside the selected card: ${unexpected.map((section) => section.fight).join(", ")}`);
  }
  const allSportsbookLines = await loadSportsbookLines(env);
  log(`[2] Event: ${event}`);
  log(`[OK] Fight sections found: ${sections.length}`);

  if (!sections.length) {
    throw new Error("No fight headings found. Use headings such as ### Fighter A vs Fighter B. Existing research was not published.");
  }

  await fs.mkdir(OUTPUT_DIR, { recursive: true });
  const createdAt = new Date().toISOString();
  const fights = [];

  for (const [index, section] of sections.entries()) {
    const sportsbookLines = getSportsbookLinesForFight(allSportsbookLines, section.fight);
    const payload = buildPayload(event, section.fight, section.externalResearchText, sportsbookLines);
    log(`[${index + 1}/${sections.length}] Sending to n8n: ${section.fight}`);
    log(`  sportsbook lines attached: ${sportsbookLines.length}`);

    try {
      let n8n;
      for (let attempt = 1; attempt <= 3; attempt++) {
        try {
          n8n = await postToN8n(webhookUrl, payload);
          if (!n8n.ok) throw new Error(`n8n failed with status ${n8n.status}`);
          const checked = normalizeAiResult(n8n.body, event, section.fight);
          if (!checked.researchAngles.length && !checked.topLean) throw new Error("n8n returned no usable research angles or top lean.");
          break;
        } catch (error) {
          if (attempt === 3) throw error;
          log(`  Retry ${attempt}/2: ${error.message}`);
          await new Promise(resolve => setTimeout(resolve, 1000));
        }
      }
      log(`  n8n response status: ${n8n.status}`);
      if (!n8n.ok) {
        fights.push({
          fight: section.fight,
          externalResearchText: section.externalResearchText,
          aiResult: null,
          status: "error",
          error: `n8n failed with status ${n8n.status}`,
          n8nResponse: n8n.body,
        });
        continue;
      }

      const aiResult = normalizeAiResult(n8n.body, event, section.fight);
      if (!aiResult.researchAngles.length && !aiResult.topLean) throw new Error("n8n returned no usable research angles or top lean.");
      fights.push({
        fight: section.fight,
        externalResearchText: section.externalResearchText,
        aiResult,
        status: "processed",
      });
    } catch (error) {
      log(`  [ERROR] ${section.fight}: ${error.message}`);
      fights.push({
        fight: section.fight,
        externalResearchText: section.externalResearchText,
        aiResult: null,
        status: "error",
        error: error.message,
      });
    }
  }

  const outputBaseName = `${slugify(event)}-research-angles`;
  const jsonPath = path.join(OUTPUT_DIR, `${outputBaseName}.json`);
  const markdownPath = path.join(OUTPUT_DIR, `${outputBaseName}.md`);
  const output = {
    event,
    eventId: env.RESEARCH_EVENT_ID || undefined,
    createdAt,
    sourceMarkdownPath: relativeResearchPath,
    fights,
  };

  await fs.writeFile(jsonPath, JSON.stringify(output, null, 2), "utf-8");
  await fs.writeFile(markdownPath, renderMarkdownReview(event, createdAt, fights), "utf-8");

  log(`[OK] JSON output: ${path.relative(OCTANT_ROOT, jsonPath)}`);
  log(`[OK] Markdown review: ${path.relative(OCTANT_ROOT, markdownPath)}`);
  const failures = fights.filter((fight) => fight.status === "error").length;
  log(`[OK] Failed fights: ${failures}`);
  if (failures) throw new Error(`${failures} fight(s) failed. Review the archived output; active research was not replaced.`);
  if (env.RESEARCH_OUTPUT_MANIFEST) await fs.writeFile(env.RESEARCH_OUTPUT_MANIFEST, jsonPath, "utf8");
}

main().catch((error) => {
  console.error(`[ERROR] ${error.message}`);
  process.exit(1);
});
