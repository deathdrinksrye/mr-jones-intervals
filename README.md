# mr-jones-intervals

Export training weeks from the **Mr Jones 2** Google Sheet (`1cWti12raoJ_UBNZs6NDj-fhQ5ap8w96K3Kp35BqvVUY`), convert `Warm up` / `Workout` / `Down Regulate` into Intervals.icu `WeightTraining` DSL, push workouts to Intervals.icu, and validate the generated Garmin `.fit` files.

## Setup (Fresh VM)

```bash
pip install -r requirements.txt
ln -sf "$(pwd)/sync_week.py" /home/antigravity/sync_week.py
```

The agent skill definition is also versioned at `skills/mr-jones-to-intervals/SKILL.md` (can be copied to `~/.gemini/skills/mr-jones-to-intervals/SKILL.md` if needed).

Set your Intervals.icu credentials when pushing:

```bash
export INTERVALS_ATHLETE_ID="i12345"   # or "0" for the API key owner
export INTERVALS_API_KEY="your_api_key"
```

## Usage

1. **Dry-run (preview latest week without pushing):**
   ```bash
   python3 sync_week.py --export --dry-run
   ```

2. **Push latest week starting on a specific Monday:**
   ```bash
   python3 sync_week.py --export --start-date YYYY-MM-DD
   ```

3. **Push a specific week or replace existing events:**
   ```bash
   python3 sync_week.py --export --week 156 --start-date YYYY-MM-DD --replace
   ```

## Conversion Rules

- **Sections:** `Warm up` (`Warmup`), `Workout` (`Main Set` + `intensity=rest` for rest steps), `Down Regulate` (`Cooldown`).
- **Lower-bound ranges:** `2-3 rounds` → `2x`, `10-15` → `10`, `:45-:60` → `45s`, `5-10 breath` → `5 breath`, `5%-8%` → `5pct`.
- **Press lap / Open:** Rep-based and breath-based steps emit `1m press lap` (`until_lap_press: true` in Intervals.icu, `duration_type='open'` in Garmin `.fit`).
- **AMRAP:** `20 min` / `20 minutes` circuits emit a single `20m` timed step.
- **Validation:** Verifies `parsed_steps == expected_steps` on the created Intervals.icu event and decodes the downloaded `.fit` file with `garmin_fit_sdk` (`0` errors).
