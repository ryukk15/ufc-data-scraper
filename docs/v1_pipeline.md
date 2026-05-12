# OCTANT V1 Pipeline

The V1 pipeline runs the full local data update flow for OCTANT.

Run it from the scraper project root:

```bash
cd /Users/morpheus/Dev/projects/octant/ufc-stat-scraper
python3 run_v1_pipeline.py
```

## What It Does

1. `run_all.py`
   - Updates the main OCTANT workbook.
   - Runs the UFC card scraper.
   - Runs the live results collector.
   - Updates `output/octant_data_hub.xlsx`.

2. `src/odds_api_collector.py`
   - Pulls latest sportsbook odds.
   - Updates `output/sportsbook_odds_hub.xlsx`.
   - Appends odds snapshots into `output/sportsbook_odds_hub_chart.xlsx`.

3. `src/ai_analysis_runner.py`
   - Reads the active/upcoming card from `output/octant_data_hub.xlsx`.
   - Sends one fight at a time to the active n8n Style Clash workflow.
   - Updates `output/fight_ai_scores.json`.
   - Updates `output/style_clash_output_review.md`.

## n8n Requirement

n8n must be running before the AI step runs.

The Style Clash workflow must be Published/Active. You should not need to click
`Execute workflow` manually.

The workflow endpoint should be:

```txt
http://localhost:5678/webhook/fight-analysis
```

Do not use the test webhook for V1:

```txt
http://localhost:5678/webhook-test/fight-analysis
```

## V1 Notes

Hype Index is a placeholder for V1 and is intentionally marked as pending in the frontend.

Style Clash is V1 AI-assisted. It works as an early research signal, but the archetypes can still
be generic when fighter data is thin. V2 will improve this with a `fighter_style_profiles` database
and a stronger archetype system.
