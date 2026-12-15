"""
export.py — Full plain-text export of the ECAM .xlam working seed.

Orchestrates a COM pass (VBA components + references), a ZIP pass (ribbon XML),
and a self-validation gate that asserts the written counts match the baseline
that inspect.py records in reports/01-preflight.json.

Run from repo root (Excel must be fully closed):
    .venv\\Scripts\\python.exe scripts\\export.py

Exit codes:
    0 — VALIDATION PASS: every component exported
    1 — pre-flight guard (Excel running) OR validation gate failure
    2 — HARD BLOCKER (VBA project locked or AccessVBOM not trusted)

Output tree (src/ — created on first run; re-runs leave unchanged files alone):
    src/vba/standard/   .bas  (standard modules, attribute header retained)
    src/vba/class/      .cls  (class modules, if any)
    src/vba/forms/      .frm + .frx  (a .frx is rewritten only when its .frm changed)
    src/vba/document/   .bas  (code only, via CodeModule.Lines, no header; empty modules are 0-byte)
    src/ribbon/customUI.xml  (legacy customUI schema, raw UTF-8 bytes)
    src/references.json      (all references, with builtin flag)

Text is normalized on export, so re-running it on an unchanged add-in produces
no git diff.

Part of ECAM (Energy Charting and Metrics).
Apache 2.0 — Copyright William E. Koran, P.E.
"""

import gc
import json
import pathlib
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

# ---------------------------------------------------------------------------
# sys.path patch — MUST run BEFORE any win32com import.
#
# When Python runs "scripts/export.py" directly it inserts "scripts/" into
# sys.path[0], shadowing stdlib 'inspect'.  Strip it; add repo root so
# "from scripts._comlib import ..." still works.
# (Same pattern as scripts/inspect.py lines 41-49)
# ---------------------------------------------------------------------------
_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
_REPO_ROOT = _SCRIPT_DIR.parent

sys.path = [p for p in sys.path if pathlib.Path(p).resolve() != _SCRIPT_DIR]

if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from scripts._comlib import (  # noqa: E402
    REPORTS_DIR,
    SOURCE_XLAM,
    WORKING_XLAM,
    SRC_DIR,
    ensure_work_dir,
)

import win32com.client  # noqa: E402
import pythoncom  # noqa: E402
import pywintypes  # noqa: E402


# ---------------------------------------------------------------------------
# VBComponent type constants (inspect.py lines 145-148)
# ---------------------------------------------------------------------------
VBEXT_CT_STDMODULE = 1
VBEXT_CT_CLASSMODULE = 2
VBEXT_CT_MSFORM = 3
VBEXT_CT_DOCUMENT = 100


# ---------------------------------------------------------------------------
# Text normalization — RAW BYTES only (never decode cp1252 to str)
# ---------------------------------------------------------------------------
def normalize_vba_text(path: pathlib.Path) -> None:
    """
    Strip the VBE's inconsistent trailing blank line; preserve CRLF + cp1252.

    Operates on raw bytes to avoid any encoding conversion — avoids corrupting
    non-ASCII characters such as the degree symbol.

    Must be applied BEFORE the .frm byte comparison in the .frx guard.
    """
    raw = path.read_bytes()
    if raw.endswith(b"\r\n\r\n"):
        raw = raw[:-2]  # remove the extra \r\n the VBE inconsistently appends
    path.write_bytes(raw)


# ---------------------------------------------------------------------------
# PRE-FLIGHT GUARD: abort if Excel is already running
# (copied verbatim from scripts/inspect.py lines 66-77)
# ---------------------------------------------------------------------------
def _check_excel_not_running() -> None:
    """Abort if any EXCEL.EXE process is active."""
    result = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE"],
        capture_output=True,
        text=True,
    )
    if "EXCEL.EXE" in result.stdout:
        print("ERROR: Excel is already running.")
        print("WARNING: close all Excel instances first, then re-run this script.")
        sys.exit(1)


# ---------------------------------------------------------------------------
# COM PASS — export all VBA components + serialize references
# ---------------------------------------------------------------------------
def _export_vba(working_xlam: pathlib.Path) -> None:
    """
    Open the working xlam via COM (ReadOnly=True), export all VBComponents
    by type, serialize 10 references, then release Excel fully.

    Component dispatch:
      Type 1 (std)      -> src/vba/standard/*.bas     (VBComponent.Export, header retained)
      Type 2 (class)    -> src/vba/class/*.cls         (VBComponent.Export, header retained)
      Type 3 (MSForm)   -> src/vba/forms/*.frm+*.frx  (temp-dir export + .frm-text guard)
      Type 100 (doc)    -> src/vba/document/*.bas      (CodeModule.Lines, header-free,
                                                         empties = 0-byte)
    NEVER call comp.Export() for type 100 — VBE silently skips it.
    """
    # Create all target directories before opening COM
    (SRC_DIR / "vba" / "standard").mkdir(parents=True, exist_ok=True)
    (SRC_DIR / "vba" / "class").mkdir(parents=True, exist_ok=True)
    (SRC_DIR / "vba" / "forms").mkdir(parents=True, exist_ok=True)
    (SRC_DIR / "vba" / "document").mkdir(parents=True, exist_ok=True)
    (SRC_DIR / "ribbon").mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    xl = win32com.client.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    xl.AutomationSecurity = 1  # msoAutomationSecurityLow

    wb = xl.Workbooks.Open(str(working_xlam), UpdateLinks=False, ReadOnly=True)

    try:
        # ---- VBProject access + lock guard (inspect.py lines 108-143) ------
        try:
            vbp = wb.VBProject
            prot = vbp.Protection  # 0=none, 1=locked
        except pywintypes.com_error as e:
            err_code = e.args[0] if e.args else None
            err_str = str(e.args)
            if err_code == -2147352567 or "1004" in err_str:
                print("HARD BLOCKER: ACCESSVBOM_NOT_TRUSTED")
                print("Enable 'Trust access to the VBA project object model' in Excel settings.")
                sys.exit(2)
            elif err_code == -2146777999 or "50289" in err_str:
                print("HARD BLOCKER: VBA_PROJECT_PASSWORD_LOCKED")
                sys.exit(2)
            else:
                print(f"HARD BLOCKER: UNKNOWN_COM_ERROR: {e}")
                sys.exit(2)

        if prot == 1:
            print("HARD BLOCKER: VBA project is password-locked.")
            sys.exit(2)

        # ---- Standard + Class modules (types 1 and 2) ---------------
        # VBComponent.Export writes attribute header — rebuild.py's Import needs it.
        # Do NOT strip the header for these file types.
        print("Exporting standard (.bas) and class (.cls) modules...")
        std_count = 0
        cls_count = 0
        for comp in vbp.VBComponents:
            if comp.Type == VBEXT_CT_STDMODULE:
                dest = SRC_DIR / "vba" / "standard" / f"{comp.Name}.bas"
                comp.Export(str(dest))
                normalize_vba_text(dest)
                std_count += 1
            elif comp.Type == VBEXT_CT_CLASSMODULE:
                dest = SRC_DIR / "vba" / "class" / f"{comp.Name}.cls"
                comp.Export(str(dest))
                normalize_vba_text(dest)
                cls_count += 1
        print(f"  std: {std_count}, cls: {cls_count}")

        # ---- UserForms with .frx guard (type 3) ---------------------------
        # Export each form to a temp directory; compare fresh .frm text to the
        # committed .frm.  Only overwrite .frx when .frm text changed (guard fires
        # on first run — no committed .frm exists yet, writes both .frm and .frx).
        # normalize_vba_text MUST run before the byte compare.
        print("Exporting UserForms (.frm + .frx) with .frx guard...")
        frm_count = 0
        temp_dir = pathlib.Path(tempfile.mkdtemp())
        try:
            for comp in vbp.VBComponents:
                if comp.Type != VBEXT_CT_MSFORM:
                    continue
                name = comp.Name
                temp_frm = temp_dir / f"{name}.frm"
                # VBE writes both .frm and .frx to temp_dir
                comp.Export(str(temp_frm))

                # Normalize BEFORE byte compare (strip trailing blank line)
                normalize_vba_text(temp_frm)

                dest_frm = SRC_DIR / "vba" / "forms" / f"{name}.frm"
                dest_frx = SRC_DIR / "vba" / "forms" / f"{name}.frx"
                fresh_bytes = temp_frm.read_bytes()

                if dest_frm.exists() and dest_frm.read_bytes() == fresh_bytes:
                    # Guard fires: .frm unchanged -> leave .frx untouched
                    pass
                else:
                    # First run (no committed .frm) or form changed -> write both
                    dest_frm.write_bytes(fresh_bytes)
                    temp_frx = temp_dir / f"{name}.frx"
                    if temp_frx.exists():
                        shutil.copy2(str(temp_frx), str(dest_frx))
                frm_count += 1
        finally:
            shutil.rmtree(str(temp_dir), ignore_errors=True)
        print(f"  frm: {frm_count}")

        # ---- Document modules (type 100) via CodeModule.Lines -------
        # NEVER call comp.Export() for type 100 — VBE silently skips it and the
        # attribute header would break rebuild.py's AddFromString.
        # CodeModule.Lines(1, n) returns code body only — no attribute header.
        print("Capturing document module code (CodeModule.Lines)...")
        doc_count = 0
        for comp in vbp.VBComponents:
            if comp.Type != VBEXT_CT_DOCUMENT:
                continue
            name = comp.Name  # codename: ThisWorkbook, Bldg1, Sheet1, ...
            cm = comp.CodeModule
            n = cm.CountOfLines
            dest = SRC_DIR / "vba" / "document" / f"{name}.bas"

            if n == 0:
                # Include every document module even if empty; 0-byte file
                dest.write_bytes(b"")
            else:
                # Read raw code (no attribute header); strip trailing blank line
                code = cm.Lines(1, n)  # str with CRLF line endings
                code_bytes = code.encode("cp1252")
                if code_bytes.endswith(b"\r\n\r\n"):
                    code_bytes = code_bytes[:-2]
                dest.write_bytes(code_bytes)
            doc_count += 1
        print(f"  doc: {doc_count}")

        # ---- References (all, with builtin flag) ---------------------------
        # Reuse exact JSON shape from inspect.py lines 196-213.
        # JSON is UTF-8 (NOT cp1252).
        print("Serializing references to src/references.json...")
        refs = []
        try:
            for ref in vbp.References:
                try:
                    fullpath = ref.FullPath
                except Exception:
                    fullpath = None
                entry = {
                    "name": ref.Name,
                    "description": ref.Description,
                    "guid": ref.GUID,
                    "major": ref.Major,
                    "minor": ref.Minor,
                    "builtin": bool(ref.BuiltIn),
                    "fullpath": fullpath,
                }
                refs.append(entry)
        except Exception as e:
            refs = [{"error": str(e)}]
        dest_refs = SRC_DIR / "references.json"
        dest_refs.write_text(json.dumps(refs, indent=2), encoding="utf-8")
        print(f"  references.json: {len(refs)} entries")

    finally:
        # ---- Full COM release ----
        # This MUST complete before the ZIP pass — Windows holds an exclusive lock
        # on the .xlam while Excel has it open.
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            xl.Quit()
        except Exception:
            pass
        del wb
        del xl
        gc.collect()
        time.sleep(0.5)  # let OS release the file lock


# ---------------------------------------------------------------------------
# ZIP PASS — extract ribbon XML
# Must run ONLY after _export_vba() completes (full COM release above)
# ---------------------------------------------------------------------------
def _extract_ribbon(working_xlam: pathlib.Path) -> None:
    """
    Extract customUI/customUI.xml from the OOXML ZIP container.

    The part path is confirmed in reports/01-preflight.json:
        schema="customUI" (legacy), part="customUI/customUI.xml"

    Must be called after the COM release sequence — Windows holds an exclusive
    lock on the .xlam while Excel is open.
    No normalization needed — VBE never touches ribbon XML during COM access.
    """
    print("Extracting ribbon XML via stdlib zipfile...")
    with zipfile.ZipFile(str(working_xlam), "r") as z:
        xml_bytes = z.read("customUI/customUI.xml")  # exact part path from 01-preflight.json

    dest = SRC_DIR / "ribbon" / "customUI.xml"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(xml_bytes)  # raw UTF-8 XML bytes — no normalization
    print(f"  src/ribbon/customUI.xml: {len(xml_bytes)} bytes")


# ---------------------------------------------------------------------------
# VALIDATION GATE — assert written counts match 01-preflight.json
# ---------------------------------------------------------------------------
def _validate_counts() -> None:
    """
    Count files written per type; assert match against the inspect.py baseline.
    Fails loudly (print per-type diff + sys.exit(1)) on any mismatch.
    """
    baseline_path = _REPO_ROOT / "reports" / "01-preflight.json"
    with open(baseline_path, encoding="utf-8") as f:
        baseline = json.load(f)
    c = baseline["vbcomponent_counts"]
    expected = {
        "std": c["std_modules"],
        "cls": c["class_modules"],
        "frm": c["user_forms"],
        "doc": c["document_modules"],
    }
    actual = {
        "std": len(list((SRC_DIR / "vba" / "standard").glob("*.bas"))),
        "cls": len(list((SRC_DIR / "vba" / "class").glob("*.cls"))),
        "frm": len(list((SRC_DIR / "vba" / "forms").glob("*.frm"))),   # count .frm not .frx
        "doc": len(list((SRC_DIR / "vba" / "document").glob("*.bas"))),
    }
    mismatches = {k: (expected[k], actual[k]) for k in expected if expected[k] != actual[k]}
    if mismatches:
        print("EXPORT VALIDATION FAILED — component count mismatch:")
        for k, (exp, act) in mismatches.items():
            print(f"  {k}: expected={exp}, actual={act}")
        sys.exit(1)

    total_actual = sum(actual.values())
    total_expected = sum(expected.values())
    print(f"VALIDATION PASS: {total_actual}/{total_expected} components exported")

    # Additional one-line summary for ribbon and references
    ribbon_path = SRC_DIR / "ribbon" / "customUI.xml"
    refs_path = SRC_DIR / "references.json"
    print(f"  ribbon: {'OK' if ribbon_path.exists() and ribbon_path.stat().st_size > 0 else 'MISSING'}")
    print(f"  references.json: {'OK' if refs_path.exists() and refs_path.stat().st_size > 0 else 'MISSING'}")


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------
def main() -> int:
    _check_excel_not_running()
    ensure_work_dir()

    print(f"Copying source to working copy: {WORKING_XLAM}")
    shutil.copy2(SOURCE_XLAM, WORKING_XLAM)

    # --- COM PASS (all VBComponents + references) ---
    print("\n=== COM PASS ===")
    _export_vba(WORKING_XLAM)

    # --- ZIP PASS (after full COM release) ---
    print("\n=== ZIP PASS ===")
    _extract_ribbon(WORKING_XLAM)

    # --- VALIDATION GATE ---
    print("\n=== VALIDATION GATE ===")
    _validate_counts()

    return 0


if __name__ == "__main__":
    sys.exit(main())
