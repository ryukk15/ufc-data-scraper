# ESPN Manual Mapping Review

Generated: 2026-05-13T15:47:35

## Summary

- Fighters processed: 10
- Auto matched: 0
- Already mapped: 0
- Manual required: 10
- Errors: 0

## Manual Required Fighters

| Fighter | Division | UFC Profile | Search Suggestion | Mapping Status | ESPN URL To Paste |
|---|---|---|---|---|---|
| Aaron Pico | Featherweight | https://www.ufc.com/athlete/aaron-pico | ESPN MMA Aaron Pico | manual_required |  |
| Abdul Azeem Badakhshi | Featherweight | https://www.ufc.com/athlete/abdul-azeem-badakhshi | ESPN MMA Abdul Azeem Badakhshi | manual_required |  |
| Abdul-Kareem Al-Selwady | Lightweight | https://www.ufc.com/athlete/abdul-kareem-al-selwady | ESPN MMA Abdul-Kareem Al-Selwady | manual_required |  |
| Abdul Rakhman Yakhyaev | Light Heavyweight | https://www.ufc.com/athlete/abdulrakhman-yakhyaev | ESPN MMA Abdul Rakhman Yakhyaev | manual_required |  |
| Abubakar Nurmagomedov | Welterweight | https://www.ufc.com/athlete/abubakar-nurmagomedov | ESPN MMA Abubakar Nurmagomedov | manual_required |  |
| Abus Magomedov | Middleweight | https://www.ufc.com/athlete/abus-magomedov | ESPN MMA Abus Magomedov | manual_required |  |
| Adrián Luna Martinetti | Bantamweight | https://www.ufc.com/athlete/juan-martinetti | ESPN MMA Adrián Luna Martinetti | manual_required |  |
| Adrian Yanez | Bantamweight | https://www.ufc.com/athlete/adrian-yanez | ESPN MMA Adrian Yanez | manual_required |  |
| Aiemann Zahabi | Bantamweight | https://www.ufc.com/athlete/aiemann-zahabi | ESPN MMA Aiemann Zahabi | manual_required |  |
| Ailin Perez | Women's Bantamweight | https://www.ufc.com/athlete/ailin-perez | ESPN MMA Ailin Perez | manual_required |  |

## How To Fix Manual Required Fighters

1. Search Google or ESPN for: `[fighter name] ESPN MMA fighter`
2. Open the ESPN result that looks like: `https://www.espn.com/mma/fighter/_/id/...`
3. Copy the ESPN URL.
4. Paste it into the `espn_profile_url` column in the `espn_fighter_mapping` sheet.
5. Run: `python3 src/espn_fighter_history_scraper.py`

Then the script will collect fight history automatically.
