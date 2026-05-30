# Research Angles API Endpoint

Oracle publishes the latest research-angle JSON to:

```txt
output/research-ai-result/active-research-angles.json
```

The backend API should expose that file as:

```txt
GET /api/research-angles
```

Expected live URL:

```txt
https://api.octantintel.com/api/research-angles
```

The response should be the raw JSON object from `active-research-angles.json`.

Example implementation logic:

```txt
read output/research-ai-result/active-research-angles.json
return it as application/json
```

If the file does not exist yet, return a `404` or an empty pending response.

Oracle command that creates/updates the active file:

```bash
cd /Users/morpheus/Dev/projects/octant/ufc-stat-scraper
node oracle/update-research-results.js
```

If the research JSON already exists and you only need to republish the newest file:

```bash
node oracle/update-research-results.js --publish-only
```
