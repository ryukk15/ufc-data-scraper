# Automatic updates and browser research submission

## Installed on Belfry

The initial runner/API proxy and cron schedule were installed with backups at:
`/home/ryuk/belfry/deployment-backups/20261001-051313`.
PM2 runs `octant-runner` and the API proxies `/api/octant/*` to loopback port 8080. A user crontab calls `run_automatic_updates.py` every five minutes. The first card/odds update succeeded and replaced the June data with current upcoming events.

The runner credential was missing and has been initialized in `.env`. Local `.env.local` and Vercel preview/production configuration were synchronized without displaying it.

## Final patch installed October 3, 2026

The final patch includes explicit Eastern-time dates, atomic workbook writes, correct odds failure codes, per-event published research and Fight Intel, incremental Oracle note merging, wrapped n8n responses, daily Style Clash, and retry throttling. Installed with backups at `/home/ryuk/belfry/deployment-backups/20261003-174254`. Server Python and Node integration tests passed; both PM2 services restarted and were saved. Authenticated public and loopback runner status returned HTTP 200.

Automatic job `074e0eb0c45e` succeeded after deployment: UFC 332's date is October 3 and n8n returned Style Clash scores for all 14 matchups. Real Oracle notes have not been submitted as part of deployment; missing research remains visible until supplied.

To reapply the saved bundle from the scraper directory:

```
scp ../output/deployment/octant-automatic-updates.tgz ../output/deployment/apply_update.py ryuk@192.168.1.212:/home/ryuk/belfry/
ssh ryuk@192.168.1.212 'python3 /home/ryuk/belfry/apply_update.py'
```

## Runtime behavior

Cards update every six hours. Odds default to six hours (`OCTANT_ODDS_INTERVAL_SECONDS` can override after checking quotas). Results update every five minutes near an event. Style Clash runs daily and when the selected event changes. Failed attempts are throttled for up to thirty minutes. The scheduler and browser jobs use the same filesystem lock.

Research never runs without supplied notes. Notes are checked against the selected event's collected matchups, processed through the active n8n webhook, and published only when generation succeeds. Published event JSON is stored separately from the compatibility active JSON. Partial Oracle submissions merge with prior notes for that event. The readiness endpoint reports researched fights versus collected fights. Job JSON/logs persist on disk; interrupted jobs can be retried after reviewing logs.

Environment: `OCTANT_SCRIPT_RUNNER_SECRET`, `PORT=8080`, `N8N_RESEARCH_ANGLES_WEBHOOK_URL`, `FIGHT_INTEL_WEBHOOK_URL`, optional `N8N_STYLE_CLASH_WEBHOOK_URL`, and existing odds/AI credentials. The runner binds loopback by default. The existing Cloudflare/API tunnel carries authenticated requests; the runner does not expose port 8080 publicly.

No PostgreSQL setup is required. PM2's existing system service restores saved processes after reboot; user cron persists independently of SSH sessions.

Tests: `python3 -m unittest discover -s tests -v`; `node --test tests/research-flow.test.cjs`.
