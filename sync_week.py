#!/usr/bin/env python3
"""Export a training week from the Mr Jones 2 Google Sheet, convert it into
Intervals.icu WeightTraining DSL, push to Intervals.icu, and validate the
generated Garmin .fit files.
"""

from __future__ import annotations

import argparse
import dataclasses
import datetime as dt
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

import garmin_fit_sdk
import openpyxl
import requests

SHEET_ID = "1cWti12raoJ_UBNZs6NDj-fhQ5ap8w96K3Kp35BqvVUY"
DEFAULT_XLSX_PATH = "/tmp/mr_jones_2.xlsx"
INTERVALS_BASE_URL = "https://intervals.icu/api/v1"


@dataclasses.dataclass
class DayWorkout:
    week_num: int
    day_num: int
    date: dt.date | None
    warmup_raw: str
    workout_raw: str
    cooldown_raw: str
    dsl: str
    expected_steps: int


def export_sheet_xlsx(sheet_id: str = SHEET_ID, out_path: str = DEFAULT_XLSX_PATH) -> str:
    """Export the Google Sheet as an .xlsx workbook via the gdrive CLI."""
    cmd = ["gdrive", "readonly", "export", sheet_id, out_path, "--format", "xlsx"]
    res = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if res.returncode != 0:
        raise RuntimeError(f"gdrive export failed ({res.returncode}): {res.stderr.strip() or res.stdout.strip()}")
    return out_path


def _parse_week_num(text: str) -> int | None:
    m = re.search(r"\bweek\s*(\d+)\b", text or "", re.IGNORECASE)
    return int(m.group(1)) if m else None


def find_week_sheet(wb: openpyxl.Workbook, week: int | None = None) -> tuple[str, int]:
    """Return (sheet_name, week_num) for the requested week or the latest week."""
    candidates: list[tuple[int, str]] = []
    for name in wb.sheetnames:
        num = _parse_week_num(name)
        if num is not None:
            candidates.append((num, name))

    if not candidates:
        raise ValueError("No 'Week N' tabs found in workbook.")

    if week is not None:
        for num, name in candidates:
            if num == week:
                return name, num
        available = ", ".join(str(n) for n, _ in candidates[-10:])
        raise ValueError(f"Week {week} not found in workbook. Latest available: {available}")

    # Pick the highest week number (or last tab if tied)
    best_num, best_name = max(candidates, key=lambda item: item[0])
    return best_name, best_num


def _cell_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val).replace("\r\n", "\n").replace("\r", "\n").strip()


def _parse_sheet_start_date(ws: Any) -> dt.date | None:
    """Read Monday start date from row 1 col B (or any date cell in row 1)."""
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        for val in row[:6]:
            if isinstance(val, dt.datetime):
                return val.date()
            if isinstance(val, dt.date):
                return val
            if isinstance(val, str):
                s = val.strip()
                for fmt in ("%Y-%m-%d", "%m-%d-%y", "%m/%d/%Y", "%m/%d/%y"):
                    try:
                        return dt.datetime.strptime(s, fmt).date()
                    except ValueError:
                        continue
    return None


def normalize_lower_bounds(text: str) -> str:
    """Apply lower-bound range and percentage normalization rules."""
    s = text.strip()
    # Percentages: 5%-8% or 10-12% -> 5pct / 10pct
    s = re.sub(r"(\d+)\s*%?\s*-\s*\d+\s*%", r"\1pct", s)
    s = re.sub(r"(\d+)\s*%", r"\1pct", s)

    # Time ranges: :45-:60 -> 45s, 30-:45 -> 30s, :30-:45 -> 30s
    s = re.sub(r":?(\d{1,2})\s*-\s*:(\d{1,2})", r"\1s", s)

    # Breath ranges: 5-10 breath(s) -> 5 breath
    s = re.sub(r"\b(\d+)\s*-\s*\d+\s*(?:breath|breaths|breadth)\b", r"\1 breath", s, flags=re.IGNORECASE)
    s = re.sub(r"\bbreadth\b", "breath", s, flags=re.IGNORECASE)

    # Numeric ranges: 10-15 -> 10, x10-15 -> x10, 3-5 -> 3 (avoid touching dates or hyphenated words)
    s = re.sub(r"(?<![A-Za-wyzA-WYZ0-9/])(\d+)\s*-\s*\d+(?!\s*(?:%|pct|mph))", r"\1", s)
    return s


def _parse_duration_token(text: str) -> str | None:
    """Extract an Intervals.icu duration token like '5m', '45s', '1m30s' if present."""
    # Ignore reps x hold cues like 'x 5 x :03'
    if re.search(r"\bx\s*\d+\s*x\s*:\d{2}\b", text, re.IGNORECASE):
        return None
    s = normalize_lower_bounds(text)
    # Ignore pause/hold cues like ':02 pause' or ':03 hold'
    s = re.sub(r":\d{2}\s*(?:pause|hold)\b[^,;]*", "", s, flags=re.IGNORECASE)

    # M:SS like 2:00, 1:30, 1:00
    m = re.search(r"(?<!\d)(\d+):(\d{2})(?!\d)", s)
    if m:
        mins, secs = int(m.group(1)), int(m.group(2))
        if mins > 0 and secs > 0:
            return f"{mins}m{secs}s"
        if mins > 0:
            return f"{mins}m"
        return f"{secs}s"

    # :SS like :45, :30
    m = re.search(r"(?<!\d):(\d{2})(?!\d)", s)
    if m:
        secs = int(m.group(1))
        return f"{secs}s"

    # X min / X minutes / Xm
    m = re.search(r"\b(\d+)\s*(?:minutes|minute|min)\b", s, re.IGNORECASE)
    if m:
        return f"{int(m.group(1))}m"

    # Xs / X sec / X seconds (including x30s)
    m = re.search(r"(?:\b|x)(\d+)\s*(?:seconds|second|sec|s)\b", s, re.IGNORECASE)
    if m:
        # Ignore 'x 5 x :03' (reps x hold)
        if not re.search(r"\bx\s*\d+\s*x\s*:\d{2}\b", text, re.IGNORECASE):
            return f"{int(m.group(1))}s"

    return None


def _clean_step_label(text: str) -> str:
    """Clean a movement/step label so it is readable and safe for Intervals.icu DSL."""
    s = normalize_lower_bounds(text)
    # Remove leading exercise prefixes like '1a:', 'A1:', 'A:'
    s = re.sub(r"^\s*(?:\d+[a-zA-Z]|[A-Za-z]\d?)\s*:\s*", "", s)
    # Collapse whitespace
    s = re.sub(r"\s+", " ", s).strip(" -:\t")
    return s


def _is_rest_line(line: str) -> bool:
    return bool(re.match(r"^\s*(?:rest|r)\s*:?\s*\d", line, re.IGNORECASE))


def _parse_rest_duration(line: str) -> str:
    dur = _parse_duration_token(line)
    if dur:
        return dur
    m = re.match(r"^\s*(?:rest|r)\s*:?\s*(\d+)\b", line, re.IGNORECASE)
    if m:
        secs = int(m.group(1))
        if secs >= 60 and secs % 60 == 0:
            return f"{secs // 60}m"
        if secs >= 60:
            return f"{secs // 60}m{secs % 60}s"
        return f"{secs}s"
    return "1m"


def _is_rounds_header(line: str) -> int | None:
    """Match '2-3 rounds', '4-5 rounds', '2-3 x', '3 rounds', or bare '1-2' -> lower-bound int."""
    s = normalize_lower_bounds(line)
    m = re.match(r"^\s*(\d+)\s*(?:rounds|round|x)?\s*$", s, re.IGNORECASE)
    if m:
        return int(m.group(1))
    return None


def _is_amrap_header(lines: list[str]) -> tuple[str, list[str]] | None:
    """Detect AMRAP/timed circuit like '20 min\\nDB Curl x 15...' or '15 min\\n1a: Monster walks...'."""
    if not lines:
        return None
    first = normalize_lower_bounds(lines[0])
    m = re.match(r"^\s*(\d+)\s*(?:minutes|minute|min)\s*$", first, re.IGNORECASE)
    if m and len(lines) > 1:
        # If there are multiple exercises (or explicit circuit), emit a single timed circuit step
        if len(lines) >= 3 or re.match(r"^\s*\d+[a-zA-Z]\s*:", lines[1]) or re.match(r"^\s*:\d{2}\s+on\b", lines[1], re.IGNORECASE):
            dur = f"{int(m.group(1))}m"
            return dur, lines[1:]
    return None


def _is_modifier_only(line: str) -> bool:
    """Return True if a line is a coaching cue/tempo/modifier rather than a standalone step."""
    low = line.strip().lower()
    if not low:
        return True
    modifier_prefixes = (
        "tempo",
        "light",
        "go light",
        "add weight",
        "add light weight",
        "supine grip",
        "seated",
        "stand on ",
        "3down",
        "stretch the ",
        "glutes/",
        "lats/",
        "upper back",
        "ankles/",
        "fwd/bk/",
        "+ bridge",
        "betweeen ea round",
        "between ea round",
    )
    if any(low.startswith(p) for p in modifier_prefixes):
        return True
    if re.match(r"^:\d{2}\s+(?:hold|pause)\b", low):
        return True
    if re.match(r"^\d+-\d+%\s+incline", low) or re.match(r"^\d+pct\s+incline", low):
        return True
    return False


def _split_blocks(raw: str) -> list[list[str]]:
    """Split a section cell into blank-line-separated blocks of non-empty lines."""
    blocks: list[list[str]] = []
    current: list[str] = []
    for raw_line in raw.split("\n"):
        line = raw_line.strip()
        if not line:
            if current:
                blocks.append(current)
                current = []
        else:
            current.append(line)
    if current:
        blocks.append(current)
    return blocks


def _merge_continuation_lines(lines: list[str]) -> list[str]:
    """Merge orphan 'x 20', '5 min' + description, and short coaching cues into one line."""
    merged: list[str] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        # Merge standalone duration line like '5 min' with the next description line
        if (
            i + 1 < len(lines)
            and re.match(r"^\s*\d+\s*(?:min|minutes|minute)\s*$", normalize_lower_bounds(line), re.IGNORECASE)
            and not _is_rest_line(lines[i + 1])
        ):
            merged.append(f"{lines[i + 1]} {line}")
            i += 2
            continue

        if not merged:
            merged.append(line)
            i += 1
            continue

        # Lines starting with 'x ...', '<N> x ...', or ':02 ...' belong to the previous exercise
        if (
            re.match(r"^\s*x\s*\S", line, re.IGNORECASE)
            or re.match(r"^\s*\d+\s*x\s*\S", line, re.IGNORECASE)
            or re.match(r"^\s*:\d{2}", line)
        ):
            merged[-1] = f"{merged[-1]} {line}"
        elif _is_modifier_only(line) and not _is_rest_line(line):
            merged[-1] = f"{merged[-1]} ({line})"
        else:
            merged.append(line)
        i += 1
    return merged


def _format_step_line(label: str, duration: str | None = None, intensity: str | None = None) -> str:
    clean = _clean_step_label(label)
    if duration:
        clean = re.sub(r"\s*(?:x\s*)?(?::?\d+(?::\d{2})?(?:\s*(?:min|minutes|minute|sec|seconds|s|m))?)\s*$", "", clean, flags=re.IGNORECASE).strip()
        if not clean:
            clean = "Work"
        step = f"- {clean} {duration}"
    else:
        step = f"- {clean} 1m press lap"

    if intensity:
        step = f"{step} intensity={intensity}"
    return step


def _detect_sets_count(lines: list[str]) -> int | None:
    """Detect '<N> x <reps>' or '<N>sets x <reps>' at start of a line or after an exercise prefix."""
    for line in lines[:4]:
        s = normalize_lower_bounds(line)
        if _is_rest_line(s):
            continue
        m = re.match(r"^\s*(\d+)\s*(?:sets?)?\s*x\s*[0-9/]+", s, re.IGNORECASE)
        if m:
            return int(m.group(1))
        if re.match(r"^\s*[A-Za-z]\d?\s*:", s):
            m2 = re.search(r"\b(\d+)\s*(?:sets?)?\s*x\s*[0-9/]+", s, re.IGNORECASE)
            if m2:
                return int(m2.group(1))
    return None


def _convert_block(lines: list[str], default_intensity: str | None = None, allow_amrap: bool = False) -> tuple[list[str], int]:
    """Convert a single block of lines into DSL lines and return (dsl_lines, step_count)."""
    if allow_amrap:
        amrap = _is_amrap_header(lines)
        if amrap:
            dur, body = amrap
            summary = "; ".join(_clean_step_label(l) for l in body if not _is_modifier_only(l))
            label = f"AMRAP ({summary})" if summary else "AMRAP"
            step = f"- {label} {dur}"
            if default_intensity:
                step += f" intensity={default_intensity}"
            return [step], 1

    rounds = _is_rounds_header(lines[0])
    if rounds is not None and len(lines) > 1:
        body_lines = _merge_continuation_lines(lines[1:])
        dsl: list[str] = [f"{rounds}x"]
        count = 0
        for line in body_lines:
            if _is_rest_line(line):
                dur = _parse_rest_duration(line)
                dsl.append(f"- Rest {dur} intensity=rest")
                count += 1
            else:
                dur = _parse_duration_token(line)
                dsl.append(_format_step_line(line, duration=dur, intensity=default_intensity))
                count += 1
        return dsl, count * rounds

    # Check for 'Exercise\n4 x 15/12/10/8\n...\nRest 2:00' or superset 'A1: ...\n3 x 10\nA2: ...'
    n_sets = _detect_sets_count(lines)
    merged = _merge_continuation_lines(lines)
    if n_sets is not None and n_sets > 1:
        labeled_exercises = [l for l in merged if re.match(r"^\s*[A-Za-z]\d+\s*:", l)]
        if len(labeled_exercises) > 1:
            # Superset (e.g. A1 + A2): keep each exercise as its own step inside n_sets x
            dsl = [f"{n_sets}x"]
            per_set_steps = 0
            for line in merged:
                if _is_rest_line(line):
                    dur = _parse_rest_duration(line)
                    dsl.append(f"- Rest {dur} intensity=rest")
                    per_set_steps += 1
                else:
                    dur = _parse_duration_token(line)
                    dsl.append(_format_step_line(line, duration=dur, intensity=default_intensity))
                    per_set_steps += 1
            return dsl, per_set_steps * n_sets

        work_parts = [l for l in merged if not _is_rest_line(l)]
        rest_parts = [l for l in merged if _is_rest_line(l)]
        work_label = " ".join(work_parts)
        dsl = [f"{n_sets}x", _format_step_line(work_label, duration=None, intensity=default_intensity)]
        per_set_steps = 1
        for r_line in rest_parts:
            dur = _parse_rest_duration(r_line)
            dsl.append(f"- Rest {dur} intensity=rest")
            per_set_steps += 1
        return dsl, per_set_steps * n_sets

    # Plain sequential steps
    dsl = []
    count = 0
    for line in merged:
        if _is_rest_line(line):
            dur = _parse_rest_duration(line)
            dsl.append(f"- Rest {dur} intensity=rest")
            count += 1
        else:
            dur = _parse_duration_token(line)
            dsl.append(_format_step_line(line, duration=dur, intensity=default_intensity))
            count += 1
    return dsl, count


def build_workout_dsl(warmup_raw: str, workout_raw: str, cooldown_raw: str) -> tuple[str, int]:
    """Convert Warm up, Workout, and Down Regulate cells into Intervals.icu WeightTraining DSL."""
    sections: list[str] = []
    total_steps = 0

    section_specs = [
        ("Warmup", warmup_raw, None, True),
        ("Main Set", workout_raw, None, True),
        ("Cooldown", cooldown_raw, None, False),
    ]

    for header, raw, default_intensity, allow_amrap in section_specs:
        blocks = _split_blocks(raw)
        if not blocks:
            continue
        sec_lines: list[str] = [header]
        for block in blocks:
            b_lines, b_steps = _convert_block(block, default_intensity=default_intensity, allow_amrap=allow_amrap)
            if b_lines:
                sec_lines.extend(b_lines)
                sec_lines.append("")
                total_steps += b_steps
        sections.append("\n".join(sec_lines).rstrip())

    dsl = "\n\n".join(sections).strip() + "\n"
    return dsl, total_steps


def load_week(xlsx_path: str, week: int | None = None, start_date: dt.date | None = None) -> list[DayWorkout]:
    """Load Day 1..Day 5 workouts from the specified week tab."""
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    sheet_name, week_num = find_week_sheet(wb, week=week)
    ws = wb[sheet_name]

    base_date = start_date or _parse_sheet_start_date(ws)
    rows = list(ws.iter_rows(min_row=1, max_row=10, values_only=True))

    row_by_label: dict[str, tuple[Any, ...]] = {}
    for row in rows:
        label = _cell_str(row[0]).lower() if row else ""
        if label.startswith("warm"):
            row_by_label["warmup"] = row
        elif label.startswith("workout"):
            row_by_label["workout"] = row
        elif label.startswith("down"):
            row_by_label["cooldown"] = row

    workouts: list[DayWorkout] = []
    for day_idx in range(1, 6):
        warmup = _cell_str(row_by_label.get("warmup", ())[day_idx]) if "warmup" in row_by_label and len(row_by_label["warmup"]) > day_idx else ""
        workout = _cell_str(row_by_label.get("workout", ())[day_idx]) if "workout" in row_by_label and len(row_by_label["workout"]) > day_idx else ""
        cooldown = _cell_str(row_by_label.get("cooldown", ())[day_idx]) if "cooldown" in row_by_label and len(row_by_label["cooldown"]) > day_idx else ""

        if not (warmup or workout or cooldown):
            continue

        dsl, expected_steps = build_workout_dsl(warmup, workout, cooldown)
        day_date = base_date + dt.timedelta(days=day_idx - 1) if base_date else None
        workouts.append(
            DayWorkout(
                week_num=week_num,
                day_num=day_idx,
                date=day_date,
                warmup_raw=warmup,
                workout_raw=workout,
                cooldown_raw=cooldown,
                dsl=dsl,
                expected_steps=expected_steps,
            )
        )

    return workouts


def count_parsed_steps(steps: list[dict[str, Any]]) -> int:
    """Count total leaf steps in an Intervals.icu workout_doc['steps'] tree."""
    total = 0
    for step in steps or []:
        nested = step.get("steps")
        if nested:
            reps = int(step.get("reps") or 1)
            total += reps * count_parsed_steps(nested)
        else:
            total += 1
    return total


def validate_fit_bytes(fit_bytes: bytes) -> list[str]:
    """Decode a Garmin .fit payload with garmin_fit_sdk and return any errors."""
    stream = garmin_fit_sdk.Stream.from_byte_array(fit_bytes)
    decoder = garmin_fit_sdk.Decoder(stream)
    _, errors = decoder.read()
    return [str(e) for e in errors]


class IntervalsClient:
    def __init__(self, athlete_id: str, api_key: str, base_url: str = INTERVALS_BASE_URL) -> None:
        self.athlete_id = athlete_id
        self.base_url = base_url.rstrip("/")
        self.session = requests.Session()
        self.session.auth = ("API_KEY", api_key)

    def list_events(self, oldest: dt.date, newest: dt.date) -> list[dict[str, Any]]:
        url = f"{self.base_url}/athlete/{self.athlete_id}/events"
        resp = self.session.get(url, params={"oldest": oldest.isoformat(), "newest": newest.isoformat()}, timeout=30)
        resp.raise_for_status()
        return resp.json()

    def delete_event(self, event_id: int) -> None:
        url = f"{self.base_url}/athlete/{self.athlete_id}/events/{event_id}"
        resp = self.session.delete(url, timeout=30)
        resp.raise_for_status()

    def create_workout_event(self, workout: DayWorkout) -> dict[str, Any]:
        if workout.date is None:
            raise ValueError(f"Day {workout.day_num} has no date; pass --start-date YYYY-MM-DD.")
        url = f"{self.base_url}/athlete/{self.athlete_id}/events"
        payload = {
            "category": "WORKOUT",
            "type": "WeightTraining",
            "start_date_local": f"{workout.date.isoformat()}T00:00:00",
            "name": f"Mr Jones W{workout.week_num} D{workout.day_num}",
            "description": workout.dsl,
        }
        resp = self.session.post(url, json=payload, timeout=30)
        resp.raise_for_status()
        return resp.json()

    def download_fit(self, event_id: int) -> bytes:
        url = f"{self.base_url}/athlete/{self.athlete_id}/events/{event_id}/download.fit"
        resp = self.session.get(url, timeout=30)
        resp.raise_for_status()
        return resp.content


def push_and_validate(
    workouts: list[DayWorkout],
    athlete_id: str,
    api_key: str,
    replace: bool = False,
    fit_dir: str = "/tmp/mr_jones_fit",
) -> None:
    client = IntervalsClient(athlete_id=athlete_id, api_key=api_key)
    dates = [w.date for w in workouts if w.date is not None]
    if not dates:
        raise ValueError("No workout dates resolved; pass --start-date YYYY-MM-DD.")

    existing = client.list_events(min(dates), max(dates)) if replace else []
    fit_out = Path(fit_dir)
    fit_out.mkdir(parents=True, exist_ok=True)

    for w in workouts:
        assert w.date is not None
        if replace:
            target_prefix = f"Mr Jones W{w.week_num} D{w.day_num}"
            for ev in existing:
                ev_date = str(ev.get("start_date_local", ""))[:10]
                if ev_date == w.date.isoformat() and ev.get("name") == target_prefix:
                    client.delete_event(int(ev["id"]))

        created = client.create_workout_event(w)
        event_id = int(created["id"])
        parsed_steps = count_parsed_steps((created.get("workout_doc") or {}).get("steps") or [])
        if parsed_steps != w.expected_steps:
            raise RuntimeError(
                f"Step count mismatch for {created.get('name')} (event {event_id}): "
                f"parsed_steps={parsed_steps} != expected_steps={w.expected_steps}"
            )

        fit_bytes = client.download_fit(event_id)
        errors = validate_fit_bytes(fit_bytes)
        if errors:
            raise RuntimeError(f"FIT validation errors for event {event_id}: {errors}")

        fit_path = fit_out / f"week_{w.week_num}_day_{w.day_num}_{w.date.isoformat()}.fit"
        fit_path.write_bytes(fit_bytes)
        print(f"Pushed & validated {created.get('name')} ({w.date}) -> {parsed_steps} steps, FIT OK ({fit_path})")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Sync Mr Jones 2 training week to Intervals.icu and validate Garmin .fit files.")
    parser.add_argument("--export", action="store_true", help="Export the latest Mr Jones 2 workbook via gdrive before parsing.")
    parser.add_argument("--xlsx", default=DEFAULT_XLSX_PATH, help=f"Path to exported .xlsx workbook (default: {DEFAULT_XLSX_PATH}).")
    parser.add_argument("--week", type=int, default=None, help="Week number to process (default: latest week in workbook).")
    parser.add_argument("--start-date", type=str, default=None, help="Monday start date (YYYY-MM-DD). Overrides sheet row 1 date.")
    parser.add_argument("--dry-run", action="store_true", help="Print generated Intervals.icu DSL without pushing.")
    parser.add_argument("--replace", action="store_true", help="Delete existing matching events on target dates before pushing.")
    parser.add_argument("--athlete-id", default=os.environ.get("INTERVALS_ATHLETE_ID", "0"), help="Intervals.icu athlete ID (or INTERVALS_ATHLETE_ID).")
    parser.add_argument("--api-key", default=os.environ.get("INTERVALS_API_KEY", ""), help="Intervals.icu API key (or INTERVALS_API_KEY).")
    parser.add_argument("--fit-dir", default="/tmp/mr_jones_fit", help="Directory to save validated .fit files.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    if args.export:
        export_sheet_xlsx(out_path=args.xlsx)

    start_date = dt.date.fromisoformat(args.start_date) if args.start_date else None
    workouts = load_week(args.xlsx, week=args.week, start_date=start_date)
    if not workouts:
        print("No workouts found for the selected week.", file=sys.stderr)
        return 1

    if args.dry_run:
        for w in workouts:
            date_str = w.date.isoformat() if w.date else "unknown-date"
            print(f"=== Week {w.week_num} Day {w.day_num} ({date_str}) | expected_steps={w.expected_steps} ===")
            print(w.dsl)
        return 0

    if not args.api_key:
        print("INTERVALS_API_KEY (or --api-key) is required unless --dry-run is set.", file=sys.stderr)
        return 2

    push_and_validate(
        workouts=workouts,
        athlete_id=args.athlete_id,
        api_key=args.api_key,
        replace=args.replace,
        fit_dir=args.fit_dir,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
