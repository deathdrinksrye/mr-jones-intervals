import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import sync_week


def test_normalize_lower_bounds():
    assert sync_week.normalize_lower_bounds("2-3 rounds") == "2 rounds"
    assert sync_week.normalize_lower_bounds("Goblet Squats x10-15") == "Goblet Squats x10"
    assert sync_week.normalize_lower_bounds("x :45-:60") == "x 45s"
    assert sync_week.normalize_lower_bounds("x 30-:45") == "x 30s"
    assert sync_week.normalize_lower_bounds("5-10 breath ea") == "5 breath ea"
    assert sync_week.normalize_lower_bounds("5%-8% incline") == "5pct incline"
    assert sync_week.normalize_lower_bounds("10-12% incline") == "10pct incline"


def test_build_workout_dsl_sections_and_amrap():
    warmup = "5 min\nCardio of your choice\n\n2-3 rounds\n1a: Banded Seated Abduction\nx 20\n1b: Straight Arm Plank\nx :45-:60"
    workout = "20 min\nDB Curl x 15\nDB OH Press x 15\nSquats x 30"
    cooldown = "Supine Fig 4 x 10 breath\nLat Pull x 5-10 breath ea"

    dsl, expected_steps = sync_week.build_workout_dsl(warmup, workout, cooldown)

    assert "Warmup\n- Cardio of your choice 5m" in dsl
    assert "2x\n- Banded Seated Abduction x 20 1m press lap\n- Straight Arm Plank 45s" in dsl
    assert "Main Set\n- AMRAP (DB Curl x 15; DB OH Press x 15; Squats x 30) 20m" in dsl
    assert "Cooldown\n- Supine Fig 4 x 10 breath 1m press lap\n- Lat Pull x 5 breath ea 1m press lap" in dsl
    # 1 (cardio) + 2*2 (warmup rounds) + 1 (AMRAP) + 2 (cooldown) = 8
    assert expected_steps == 8


def test_sets_and_rest_block():
    workout = "A: Barbell Bench Press\n4 x 15/12/10/8\nAdd weight ea set if possible\nRest 2:00"
    dsl, expected_steps = sync_week.build_workout_dsl("", workout, "")

    assert "4x\n- Barbell Bench Press 4 x 15/12/10/8 (Add weight ea set if possible) 1m press lap\n- Rest 2m intensity=rest" in dsl
    assert expected_steps == 8


def test_count_parsed_steps_nested():
    steps = [
        {"duration": 300},
        {"reps": 3, "steps": [{"duration": 60}, {"duration": 90}]},
    ]
    assert sync_week.count_parsed_steps(steps) == 7
