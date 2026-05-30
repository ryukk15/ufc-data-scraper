# OCTANT Oracle Research Results Workflow

Oracle is the OCTANT layer that turns collected fight data and outside research notes into
saved research signals. The frontend does not call n8n or generate these files live.
It only reads the prepared output that Oracle syncs into `octant-web/src/data`.

Run these commands from the scraper project root:

```bash
cd /Users/morpheus/Dev/projects/octant/ufc-stat-scraper
```

## Full Research Update

Generate research angles through n8n, then sync the latest saved result into the frontend:

```bash
node oracle/update-research-results.js
```

This runs:

1. `node oracle/generate-research-ai-results.js`
2. `node oracle/sync-research-ai-result.js`

## Sync Only

If research results already exist and you only want to copy the latest saved result into the
frontend data folder:

```bash
node oracle/update-research-results.js --sync-only
```

## Generate Only

```bash
node oracle/generate-research-ai-results.js
```

This script:

- Reads Oracle config from `ufc-stat-scraper/.env`
- Loads `EVENT_RESEARCH_MD_PATH`
- Splits the markdown research file into one section per fight
- Sends each fight payload to `N8N_RESEARCH_ANGLES_WEBHOOK_URL`
- Saves JSON and markdown review output into `output/research-ai-result/`

Required `.env` values:

```env
N8N_RESEARCH_ANGLES_WEBHOOK_URL=http://localhost:5678/webhook/research-angles
EVENT_RESEARCH_MD_PATH=src/ufc_betting_data_DFSBYNUM/ufc-vegas-117-research.md
```

## Sync Only Script

```bash
node oracle/sync-research-ai-result.js
```

This copies saved Oracle output into:

```txt
/Users/morpheus/Dev/projects/octant/octant-web/src/data/research_ai_result/
```

It also updates:

```txt
active-research-angles.json
active-research-angles.md
```

Those active files are what the frontend reads.

## Grade Research Results

After an event has results, run:

```bash
node oracle/report-research-grades.js
```

This reads:

```txt
octant-web/src/data/research_ai_result/active-research-angles.json
ufc-stat-scraper/output/octant_data_hub.xlsx
octant-web/src/lib/betGrading.ts
```

Then it writes the report into:

```txt
/Users/morpheus/Dev/projects/octant/RESEARCH-RESULT/
```

## n8n Requirement

n8n must be running before `node oracle/generate-research-ai-results.js`.
The workflow must be Published/Active, using the production webhook URL.

The local default is:

```txt
http://localhost:5678/webhook/research-angles
```

When n8n moves to Belfry, update `N8N_RESEARCH_ANGLES_WEBHOOK_URL` in
`ufc-stat-scraper/.env`.

## Frontend Boundary

`octant-web` should stay display-only for this workflow. It should not own Oracle scripts,
call n8n directly, or store Oracle webhook config. The frontend only reads the synced output.
