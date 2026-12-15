"""
generate_data.py — Deterministic synthetic dataset generator for ECAM round-trip test.

Produces data/ecam_sample.xlsx: ~2 weeks of 15-minute interval readings (timestamp + kW
+ OAT_F) in the exact shape ECAM's data-load workflow ingests (iTimeCols=1, single-column
combined DateTime mode).  The dataset is used as Phase 4 smoke-test input.

Output:
    data/ecam_sample.xlsx  (git-tracked; small, deterministic, synthetic-only)
    Row 1: headers  DateTime / kW / OAT_F
    Rows 2-1345: 14 days x 96 intervals = 1,344 data rows at 15-min cadence
    Column A: real Excel datetime serial (datetime.datetime object; number_format
              "YYYY-MM-DD HH:MM") — ECAM's IsDate() returns True for these values
    Column B: average kW for the interval (float, rounded to 2 dp)
    Column C: outdoor air temperature in degrees F (float, rounded to 1 dp)

Determinism: fixed seed=42; one random.Random instance threaded through all calls
in fixed iteration order.  Re-running this script yields an identical value sequence.

Run from repo root (no Excel required — pure Python + openpyxl):
    .venv\\Scripts\\python.exe scripts\\generate_data.py

Exit codes:
    0 — success: data/ecam_sample.xlsx written
    1 — error (unexpected exception)

ECAM Open-Source Round-Trip Feasibility Test
Apache 2.0 — Copyright William E. Koran, P.E.
"""

import datetime
import math
import pathlib
import random
import sys

# ---------------------------------------------------------------------------
# sys.path patch — project-wide convention (mirror export.py lines 49-55).
#
# When Python runs "scripts/generate_data.py" directly it inserts "scripts/"
# into sys.path[0], shadowing stdlib 'inspect'.  Strip it; add repo root so
# "from scripts._comlib import ..." still works if ever needed.
# ---------------------------------------------------------------------------
_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
_REPO_ROOT = _SCRIPT_DIR.parent

sys.path = [p for p in sys.path if pathlib.Path(p).resolve() != _SCRIPT_DIR]

if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from openpyxl import Workbook  # noqa: E402

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

SEED = 42  # fixed — do not change after commit (byte-stability contract)
OUTPUT_PATH = _REPO_ROOT / "data" / "ecam_sample.xlsx"

# ---------------------------------------------------------------------------
# DETERMINISM CONTRACT: this math is byte-stable; do not change once committed.
# ---------------------------------------------------------------------------


def _oat_f(dt: datetime.datetime, rng: random.Random) -> float:
    """Sinusoidal diurnal OAT centred at 38 F.

    Each interval call consumes one rng.uniform draw, advancing the shared
    RNG state.  The mean shifts ±3 F day-to-day; the diurnal swing is ±8 F.
    """
    hour_frac = dt.hour + dt.minute / 60
    daily_mean = 38 + rng.uniform(-3, 3)
    return daily_mean + 8 * math.sin(math.pi * (hour_frac - 6) / 12)


def _kw(dt: datetime.datetime, oat: float, rng: random.Random) -> float:
    """Building load = base + cooling(OAT) + occupancy(time-of-day) + noise.

    kW rises with OAT (cooling load) and with weekday business-hours occupancy.
    Each call consumes one rng.gauss draw.
    """
    is_weekday = dt.weekday() < 5  # Monday=0 .. Friday=4
    hour_frac = dt.hour + dt.minute / 60
    occupancy = 1.0 if (is_weekday and 7 <= hour_frac < 18) else 0.2
    base = 90.0
    cooling = max(0, (oat - 45) * 3.5)
    peak_shape = (
        max(0, math.sin(math.pi * (hour_frac - 7) / 11))
        if occupancy > 0.5
        else 0
    )
    noise = rng.gauss(0, 8)
    return base + cooling + occupancy * 220 * peak_shape + noise


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> int:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    # Header row
    ws["A1"] = "DateTime"
    ws["B1"] = "kW"
    ws["C1"] = "OAT_F"

    # Data rows: 14 days × 96 intervals = 1,344 rows
    start = datetime.datetime(2024, 1, 15, 0, 0)
    interval = datetime.timedelta(minutes=15)
    # ONE generator, seeded once, threaded through every interval in order.
    rng = random.Random(SEED)

    for i in range(1344):
        dt = start + interval * i
        oat = _oat_f(dt, rng)           # consumes one rng.uniform
        kw = _kw(dt, oat, rng)          # consumes one rng.gauss
        row = i + 2

        # Column A: datetime object -> openpyxl writes real Excel serial
        cell = ws.cell(row=row, column=1, value=dt)
        cell.number_format = "YYYY-MM-DD HH:MM"   # display only; value stays numeric

        ws.cell(row=row, column=2, value=round(kw, 2))
        ws.cell(row=row, column=3, value=round(oat, 1))

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(OUTPUT_PATH))
    print(f"Wrote {OUTPUT_PATH}  ({ws.max_row} rows total, {ws.max_row - 1} data rows)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
