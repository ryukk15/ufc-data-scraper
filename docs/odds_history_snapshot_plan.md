# OCTANT Odds History Snapshot Plan

## Latest Odds vs History Odds

`output/sportsbook_odds_hub.xlsx` is the latest odds workbook. It should always represent the most recent sportsbook state from the latest collector run.

`output/sportsbook_odds_hub_chart.xlsx` is the history workbook. It keeps timestamped snapshots over time for charting and line movement analysis.

## How `odds_history` Works

The odds API collector calls The Odds API once, then uses that same response for both files:

1. It updates `sportsbook_odds_hub.xlsx` with the current/latest sportsbook odds.
2. It appends real sportsbook odds into `sportsbook_odds_hub_chart.xlsx` on the `odds_history` sheet.

Each snapshot stores one row per fighter outcome. For example, one DraftKings moneyline fight creates two history rows: one for Fighter A and one for Fighter B.

## Why Snapshots Append

Chart data needs history. If the collector overwrote `odds_history`, OCTANT would only know the latest line and could not show drift or movement.

Appending preserves every timestamped reading, so the frontend can later plot a fighter's odds across time.

The duplicate guard prevents duplicate rows from the same exact collector run:

`snapshot_time_utc + fight_id + sportsbook + fighter_name + market_type`

## Intended Future Schedule

No scheduler is active yet. For now, the script only runs when manually triggered.

Future automation plan:

- Normal: once per day at noon
- One day before fight: every 6 hours
- Fight day: every hour

Cron, systemd, or server automation should handle that schedule later.

## Frontend Plan

The frontend Odds Drift chart will eventually read `odds_history`, group rows by fight, sportsbook, fighter, and market, then plot odds over time.

For now, this file only prepares the chart data source. The frontend should continue using `sportsbook_odds_hub.xlsx` for latest/current odds.
