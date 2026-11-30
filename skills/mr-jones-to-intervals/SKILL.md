---
name: mr-jones-to-intervals
description: Export the latest (or specified) week from the Mr Jones 2 Google Sheet, convert Warm up / Workout / Down Regulate into Intervals.icu press-lap + timer WeightTraining DSL, push to Intervals.icu, and download/validate Garmin .fit files.
---
# Mr Jones 2 → Intervals.icu & Garmin FIT Sync

Use `/home/antigravity/sync_week.py` to export a training week from **Mr Jones 2** (`1cWti12raoJ_UBNZs6NDj-fhQ5ap8w96K3Kp35BqvVUY`), convert it to Intervals.icu `WeightTraining` DSL, push it to Intervals.icu, and validate the generated Garmin `.fit` files.

## Quick Run

1. **Dry-run (preview latest week without pushing):**
   ```bash
   python3 /home/antigravity/sync_week.py --export --dry-run
   ```

2. **Push latest week starting on a specific Monday:**
   ```bash
   python3 /home/antigravity/sync_week.py --export --start-date YYYY-MM-DD
   ```

3. **Push a specific week or update existing events:**
   ```bash
   python3 /home/antigravity/sync_week.py --export --week 156 --start-date YYYY-MM-DD --replace
   ```

## Conversion Rules Enforced by `sync_week.py`
- **Sections**: `Warm up` (`intensity=warmup`), `Workout` (`intensity=active` / `intensity=rest`), `Down Regulate` (`intensity=cooldown`).
- **Lower-bound ranges**: `2-3 rounds` → `2x`, `10-15` → `10`, `:45-:60` → `45s`, `5-10 breath` → `5 breath`, `5%-8%` → `5pct`.
- **Press lap / Open**: Rep-based and breath-based steps emit `1m press lap` (parsed by Intervals.icu as `until_lap_press: true` and exported to Garmin `.fit` as `duration_type='open'`).
- **AMRAP**: `20 min` / `20 minutes` circuits emit a single `20m` timed step.
- **Validation**: Every pushed event is checked for dropped DSL lines (`parsed_steps == expected_steps`) and its `.fit` file is decoded with `garmin_fit_sdk` (`0` errors).
