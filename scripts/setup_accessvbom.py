"""
setup_accessvbom.py — Idempotent AccessVBOM registry check/enable (PREP-02).

Reads the AccessVBOM DWORD at HKCU\\Software\\Microsoft\\Office\\16.0\\Excel\\Security,
sets it to 1 if needed, reads back to confirm it stuck, detects GPO suppression,
and writes a machine-readable JSON sidecar to reports/01-preflight.accessvbom.json.

MUST be run BEFORE any COM Excel instance is launched (D-08).
Uses ONLY Python stdlib — no win32com/pywin32, no Excel session.

Exit codes:
  0 — AccessVBOM is confirmed = 1 (happy path)
  2 — Hard blocker: key could not be set (GPO suppression detected)

ECAM Open-Source Round-Trip Feasibility Test
Apache 2.0 — Copyright William E. Koran, P.E.
"""

import json
import pathlib
import sys
import winreg

# Ensure repo root is on sys.path so `scripts._comlib` is importable whether
# this file is run as `python scripts/setup_accessvbom.py` (from repo root) or
# as `python -m scripts.setup_accessvbom`.
_REPO_ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

# Import constants from _comlib (no COM calls in this module)
from scripts._comlib import (  # noqa: E402
    ACCESSVBOM_KEY_PATH,
    ACCESSVBOM_VALUE,
    GPO_HKCU,
    GPO_HKLM,
    REPORTS_DIR,
    ensure_work_dir,
)


def read_accessvbom() -> int | str:
    """Read AccessVBOM DWORD from HKCU. Returns int value or 'KEY_NOT_FOUND'."""
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, ACCESSVBOM_KEY_PATH, 0, winreg.KEY_READ)
        value, _ = winreg.QueryValueEx(key, ACCESSVBOM_VALUE)
        winreg.CloseKey(key)
        return value
    except FileNotFoundError:
        return "KEY_NOT_FOUND"


def set_accessvbom() -> None:
    """Set AccessVBOM DWORD to 1 under HKCU. Creates the Security subkey if absent."""
    try:
        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER, ACCESSVBOM_KEY_PATH, 0, winreg.KEY_SET_VALUE
        )
    except FileNotFoundError:
        # Security subkey does not exist — create it
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, ACCESSVBOM_KEY_PATH)

    winreg.SetValueEx(key, ACCESSVBOM_VALUE, 0, winreg.REG_DWORD, 1)
    winreg.CloseKey(key)


def check_gpo_key(hive, key_path: str) -> tuple[bool, int | None]:
    """
    Attempt to open the given GPO policy key.

    Returns (present: bool, accessvbom_value: int | None).
    """
    root = winreg.HKEY_CURRENT_USER if hive == "HKCU" else winreg.HKEY_LOCAL_MACHINE
    try:
        key = winreg.OpenKey(root, key_path, 0, winreg.KEY_READ)
        try:
            val, _ = winreg.QueryValueEx(key, ACCESSVBOM_VALUE)
            winreg.CloseKey(key)
            return True, val
        except FileNotFoundError:
            winreg.CloseKey(key)
            return True, None  # Key exists but AccessVBOM value not set
    except FileNotFoundError:
        return False, None


def main() -> None:
    ensure_work_dir()

    result: dict = {
        "key_path": f"HKCU\\{ACCESSVBOM_KEY_PATH}\\{ACCESSVBOM_VALUE}",
        "before": None,
        "after": None,
        "stuck": None,
        "gpo_hkcu_present": None,
        "gpo_hklm_present": None,
        "gpo_hkcu_accessvbom": None,
        "gpo_hklm_accessvbom": None,
        "hard_blocker": None,
    }

    # Step 1: Read current state
    before_val = read_accessvbom()
    result["before"] = before_val

    # Step 2: Set to 1 if not already
    if before_val != 1:
        set_accessvbom()

    # Step 3: Read-back to confirm
    after_val = read_accessvbom()
    result["after"] = after_val
    result["stuck"] = after_val == 1

    # Step 4: GPO detection (informational)
    gpo_hkcu_present, gpo_hkcu_val = check_gpo_key("HKCU", GPO_HKCU)
    gpo_hklm_present, gpo_hklm_val = check_gpo_key("HKLM", GPO_HKLM)

    result["gpo_hkcu_present"] = gpo_hkcu_present
    result["gpo_hklm_present"] = gpo_hklm_present
    result["gpo_hkcu_accessvbom"] = gpo_hkcu_val
    result["gpo_hklm_accessvbom"] = gpo_hklm_val

    # Step 5: Hard-blocker handling (D-09)
    if not result["stuck"]:
        result["hard_blocker"] = "GPO_SUPPRESSED_ACCESSVBOM"
        _write_json(result)
        print(
            f"HARD BLOCKER: AccessVBOM could not be set (GPO suppression suspected). "
            f"before={before_val} after={after_val}"
        )
        sys.exit(2)

    # Step 6: Write JSON sidecar (always)
    _write_json(result)

    # Step 7: Human-readable one-liner
    print(f"AccessVBOM: before={before_val} after={after_val} stuck={result['stuck']}")

    sys.exit(0)


def _write_json(result: dict) -> None:
    """Write result dict to reports/01-preflight.accessvbom.json."""
    out_path = REPORTS_DIR / "01-preflight.accessvbom.json"
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(result, fh, indent=2)
    # Print path so the human log shows where the file landed
    print(f"Report written: {out_path}")


if __name__ == "__main__":
    main()
