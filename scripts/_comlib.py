"""
_comlib.py — Shared constants and paths for ECAM round-trip scripts.

No COM calls, no side effects on import beyond defining constants and one
helper function. Reused by setup_accessvbom.py, inspect.py,
skeleton_roundtrip.py (Plans 01-01, 01-02, 01-03), and
rebuild.py (Plan 03-01).

ECAM Open-Source Round-Trip Feasibility Test
Apache 2.0 — Copyright William E. Koran, P.E.
"""

import os
import pathlib

# ---------------------------------------------------------------------------
# Office version
# ---------------------------------------------------------------------------
OFFICE_VERSION = "16.0"  # Used by Office 2016/2019/2021/365 (all Click-to-Run & MSI)

# ---------------------------------------------------------------------------
# AccessVBOM registry paths
# ---------------------------------------------------------------------------
ACCESSVBOM_KEY_PATH = r"Software\Microsoft\Office\16.0\Excel\Security"
ACCESSVBOM_VALUE = "AccessVBOM"

# GPO policy key paths (informational — presence indicates GPO suppression)
GPO_HKCU = r"SOFTWARE\Policies\Microsoft\Office\16.0\Excel\Security"
GPO_HKLM = r"SOFTWARE\Policies\Microsoft\Office\16.0\Excel\Security"

# ---------------------------------------------------------------------------
# Filesystem paths
# ---------------------------------------------------------------------------
REPO_ROOT = pathlib.Path(__file__).resolve().parent.parent

# Source seed — pristine original (read/copy only, never modify).
# Reverted from the v6r7 RefEdit-replaced derivative on 2026-06-08: the RefEdit
# failure that motivated v6r7 was a local Trust Center ActiveX setting, not a code
# defect, so the pristine v6r6 original is the correct round-trip seed. v6r7 abandoned.
# Override with the ECAM_SEED_XLAM environment variable to use a seed elsewhere.
SOURCE_XLAM = pathlib.Path(
    os.environ.get("ECAM_SEED_XLAM", REPO_ROOT / "ECAM_v6r6_2023-01-06.xlam")
)

# Derived working copies (live under scripts/_work/, git-ignored, incl. the rebuild output)
WORKING_XLAM = REPO_ROOT / "scripts" / "_work" / "ECAM_working.xlam"
SKELETON_XLAM = REPO_ROOT / "scripts" / "_work" / "ECAM_skeleton.xlam"
REBUILT_XLAM = REPO_ROOT / "scripts" / "_work" / "ECAM_rebuilt.xlam"

# Reports output directory
REPORTS_DIR = REPO_ROOT / "reports"

# Export source tree root (Phase 2 — CONTEXT.md D-04 "add a SRC_DIR constant here")
SRC_DIR = REPO_ROOT / "src"


# ---------------------------------------------------------------------------
# Helper
# ---------------------------------------------------------------------------
def ensure_work_dir() -> None:
    """Create scripts/_work/ and reports/ directories if they do not exist."""
    (REPO_ROOT / "scripts" / "_work").mkdir(parents=True, exist_ok=True)
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
