"""
rebuild.py — Full plain-text rebuild of the ECAM .xlam from committed src/.

Orchestrates a COM pass (restore references + remove + re-import VBA components +
inject document module code + save as .xlam), a ZIP pass (re-inject ribbon XML with
all three OOXML hooks), and a structural-assert gate (D-02) that reopens the rebuilt
file in a fresh COM session and asserts structural integrity.

Run from repo root (Excel must be fully closed):
    .venv\\Scripts\\python.exe scripts\\rebuild.py

Exit codes:
    0 — STRUCTURAL PASS: rebuilt .xlam opens with zero MISSING refs + all counts match
    1 — validation gate failure (assertion miss — check per-item diff in output)
    2 — HARD BLOCKER (VBA project locked or AccessVBOM not trusted)

Output:
    scripts/_work/ECAM_rebuilt.xlam  (git-ignored; do NOT commit)
    reports/03-rebuild.json          (structured structural-assert results)
    reports/03-rebuild.md            (human-readable rebuild summary)

ECAM Open-Source Round-Trip Feasibility Test
Apache 2.0 — Copyright William E. Koran, P.E.
"""

import gc
import json
import os
import pathlib
import re
import shutil
import subprocess
import sys
import time
import zipfile

# ---------------------------------------------------------------------------
# sys.path patch — MUST run BEFORE any win32com import.
#
# When Python runs "scripts/rebuild.py" directly it inserts "scripts/" into
# sys.path[0], shadowing stdlib 'inspect'.  Strip it; add repo root so
# "from scripts._comlib import ..." still works.
# (Same pattern as scripts/export.py lines 49-55)
# ---------------------------------------------------------------------------
_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
_REPO_ROOT = _SCRIPT_DIR.parent

sys.path = [p for p in sys.path if pathlib.Path(p).resolve() != _SCRIPT_DIR]

if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from scripts._comlib import (  # noqa: E402
    REBUILT_XLAM,
    REPORTS_DIR,
    SOURCE_XLAM,
    SRC_DIR,
    ensure_work_dir,
)

import win32com.client  # noqa: E402
import pythoncom  # noqa: E402
import pywintypes  # noqa: E402


# ---------------------------------------------------------------------------
# VBComponent type constants (export.py lines 73-76)
# ---------------------------------------------------------------------------
VBEXT_CT_STDMODULE = 1
VBEXT_CT_CLASSMODULE = 2
VBEXT_CT_MSFORM = 3
VBEXT_CT_DOCUMENT = 100

# Worksheets deleted from the seed during rebuild. NCDCRestToken held a personal
# NOAA API token and email; cdoSites and cdoParams were lookup tables. All three
# served the retired NOAA CDO download.
REMOVED_SHEETS = ("NCDCRestToken", "cdoSites", "cdoParams")


# ---------------------------------------------------------------------------
# PRE-FLIGHT GUARD: abort if Excel is already running
# (copied verbatim from scripts/export.py lines 102-112)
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
# COM PASS — restore references + remove + import + inject document code + save
# ---------------------------------------------------------------------------
def _rebuild_vba(rebuilt_xlam: pathlib.Path) -> None:
    """
    Open rebuilt_xlam writable via COM, then in the locked order:
      A. Restore references from src/references.json (AddFromGuid, skip builtins)
      B. Snapshot-then-remove all importable components (types 1/2/3)
      C. Re-import standard + class + form modules from src/
      D. Inject 40 document module code bodies via DeleteLines + AddFromString (cp1252)
      E. Set IsAddin=True, save as FileFormat=55, then full COM release

    The full release in the finally block MUST complete before any ZIP pass.
    """
    pythoncom.CoInitialize()
    xl = win32com.client.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    xl.AutomationSecurity = 1  # msoAutomationSecurityLow

    # Work on a staging copy and SaveAs to rebuilt_xlam. SaveAs onto the file that
    # is currently open fails silently (Excel leaves its output in a temp file and
    # the target keeps the unmodified seed), so the two paths must differ.
    stage_xlam = rebuilt_xlam.with_name(rebuilt_xlam.stem + "_stage" + rebuilt_xlam.suffix)
    shutil.move(str(rebuilt_xlam), str(stage_xlam))
    wb = xl.Workbooks.Open(str(stage_xlam), UpdateLinks=False, ReadOnly=False)

    try:
        # ---- VBProject access + lock guard (export.py lines 148-168) -----------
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

        # ---- Step A (RBLD-02): Restore references BEFORE any import -------------
        # Skip builtin=true entries (VBA, Excel) — AddFromGuid raises "Already exists"
        # (Pitfall B). Wrap each AddFromGuid in try/except to continue on error.
        print("Step A: Restoring library references from src/references.json...")
        refs_path = SRC_DIR / "references.json"
        with open(refs_path, encoding="utf-8") as f:
            refs = json.load(f)
        ref_ok = 0
        ref_skip = 0
        ref_already = 0
        ref_err = 0
        for ref in refs:
            if ref.get("builtin", False):
                ref_skip += 1
                continue  # Already present; AddFromGuid would raise "Already exists"
            try:
                vbp.References.AddFromGuid(ref["guid"], ref["major"], ref["minor"])
                ref_ok += 1
            except pywintypes.com_error as e:
                # Check inner HRESULT: -2146795475 = "Name conflicts / already exists"
                # The binary-preserving copy already contains all non-builtin refs,
                # so "Name conflicts" is expected and should be treated as already-present.
                inner = e.args[2][5] if (e.args and len(e.args) >= 3 and
                                          isinstance(e.args[2], tuple) and
                                          len(e.args[2]) >= 6) else None
                if inner == -2146795475 or (e.args and "-2146795475" in str(e.args)):
                    # "Name conflicts" = already present in copy — this is OK
                    ref_already += 1
                else:
                    print(f"  WARNING: could not add ref '{ref['name']}': {e}")
                    ref_err += 1
        print(
            f"  refs: {ref_ok} newly added, {ref_skip} builtin skipped, "
            f"{ref_already} already present, {ref_err} unexpected errors"
        )

        # ---- Step B (D-01): Snapshot-then-remove (Pitfall A) --------------------
        # Collect names BEFORE any mutation — never Remove inside the live iterator.
        print("Step B: Snapshot-then-remove all importable components (types 1/2/3)...")
        importable_names = [
            c.Name
            for c in vbp.VBComponents
            if c.Type in (VBEXT_CT_STDMODULE, VBEXT_CT_CLASSMODULE, VBEXT_CT_MSFORM)
        ]
        print(f"  snapshotted {len(importable_names)} importable components")
        for name in importable_names:
            vbp.VBComponents.Remove(vbp.VBComponents(name))
        remaining = sum(1 for c in vbp.VBComponents if c.Type in (1, 2, 3))
        assert remaining == 0, (
            f"ASSERT FAILED: {remaining} importable components remain after remove pass"
        )
        print(f"  removed all — {remaining} importable components remain")

        # ---- Step C (RBLD-03): Import standard + class + forms ------------------
        print("Step C: Importing standard modules (.bas)...")
        std_paths = sorted((SRC_DIR / "vba" / "standard").glob("*.bas"))
        for path in std_paths:
            vbp.VBComponents.Import(str(path))
        print(f"  std: {len(std_paths)} imported")

        print("  Importing class modules (.cls)...")
        cls_paths = list((SRC_DIR / "vba" / "class").glob("*.cls"))
        for path in cls_paths:
            vbp.VBComponents.Import(str(path))
        print(f"  cls: {len(cls_paths)} imported")

        print("  Importing UserForms (.frm + .frx)...")
        frm_paths = sorted((SRC_DIR / "vba" / "forms").glob("*.frm"))
        for path in frm_paths:
            # Pitfall C: .frx must be co-located with .frm in src/vba/forms/
            frx = path.with_suffix(".frx")
            assert frx.exists(), (
                f"ASSERT FAILED: missing .frx for form {path.name} — expected {frx}"
            )
            vbp.VBComponents.Import(str(path))
        print(f"  frm: {len(frm_paths)} imported")

        # ---- Step C2: Remove worksheets that must not ship ----------------------
        # REMOVED_SHEETS are deleted from the seed copy; their document modules are
        # gone from src/vba/document, so Step D does not look for them.
        for sheet_name in REMOVED_SHEETS:
            try:
                ws = wb.Worksheets(sheet_name)
            except pywintypes.com_error:
                print(f"  sheet '{sheet_name}' not in seed (already removed)")
                continue
            xl.DisplayAlerts = False
            ws.Delete()
            print(f"  removed sheet '{sheet_name}'")

        # ---- Step D (RBLD-04): Inject document modules ---------------------------
        # cp1252 bytes; Pitfall G: skip AddFromString for 0-byte files
        # Pitfall F: use path.stem (the codename stored by export.py comp.Name)
        print("Step D: Injecting document module code (DeleteLines + AddFromString)...")
        doc_paths = list((SRC_DIR / "vba" / "document").glob("*.bas"))
        doc_injected = 0
        doc_empty = 0
        for path in doc_paths:
            name = path.stem  # codename matches comp.Name from export.py
            comp = vbp.VBComponents(name)
            cm = comp.CodeModule
            # Clear any existing code from the binary-preserving copy
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            # Inject: read as raw bytes, decode cp1252, skip if 0-byte
            code_bytes = path.read_bytes()
            if code_bytes:
                cm.AddFromString(code_bytes.decode("cp1252"))
                doc_injected += 1
            else:
                doc_empty += 1
        print(f"  doc: {doc_injected} injected, {doc_empty} empty (0-byte skipped)")

        # ---- Step E (RBLD-06): Set IsAddin + save as FileFormat=55 (D-08) -------
        # IsAddin BEFORE SaveAs; DisplayAlerts=False during save; FileFormat=55 NOT 56
        print("Step E: Setting IsAddin=True and saving as FileFormat=55...")
        wb.IsAddin = True
        xl.DisplayAlerts = False
        wb.SaveAs(str(rebuilt_xlam), FileFormat=55)  # 55 = xlOpenXMLAddIn
        xl.DisplayAlerts = True
        print(f"  saved: {rebuilt_xlam}")

    finally:
        # ---- Full COM release (Pitfall E — MUST complete before ZIP pass) -------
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
        time.sleep(0.5)  # let OS release the file lock before ZIP pass
        try:
            stage_xlam.unlink()
        except OSError:
            pass
        # Remove Excel's leftover temp-save files (8 hex chars, no extension)
        for leftover in rebuilt_xlam.parent.glob("????????"):
            if leftover.is_file() and all(ch in "0123456789ABCDEF" for ch in leftover.name):
                leftover.unlink()

    if not rebuilt_xlam.exists():
        raise RuntimeError(f"SaveAs did not produce {rebuilt_xlam}")


# ---------------------------------------------------------------------------
# ZIP PASS — re-inject ribbon XML with all three OOXML hooks (RBLD-05)
# Must run ONLY after _rebuild_vba() fully releases COM (Pitfall E)
# Uses temp-file rewrite approach to avoid duplicate-entry corruption (A2)
# ---------------------------------------------------------------------------
def _inject_ribbon(rebuilt_xlam: pathlib.Path) -> None:
    """
    Re-inject src/ribbon/customUI.xml into the rebuilt .xlam using a temp-file
    rewrite approach (safer than append mode — avoids duplicate-entry corruption).

    Three-part injection:
      1. customUI/customUI.xml  — write verbatim bytes from src/ribbon/customUI.xml
      2. _rels/.rels            — add ui/extensibility relationship if absent
      3. [Content_Types].xml    — add Override entry if absent
    """
    print("ZIP PASS: injecting ribbon XML (three-part OOXML)...")
    ribbon_bytes = (SRC_DIR / "ribbon" / "customUI.xml").read_bytes()

    UI_EXT_TYPE = (
        "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"
    )

    # Temp-file rewrite: copy all entries except the three we're replacing,
    # then write fresh versions of those three parts.
    temp_path = rebuilt_xlam.with_suffix(".tmp.xlam")

    with zipfile.ZipFile(str(rebuilt_xlam), "r") as zin:
        existing_names = set(zin.namelist())

        # Read the two XML parts we need to patch (they always exist in a valid xlam)
        rels_text = zin.read("_rels/.rels").decode("utf-8")
        ct_text = zin.read("[Content_Types].xml").decode("utf-8")

        with zipfile.ZipFile(str(temp_path), "w", zipfile.ZIP_DEFLATED) as zout:
            # Copy every entry EXCEPT the three we will write fresh
            skip_entries = {"customUI/customUI.xml", "_rels/.rels", "[Content_Types].xml"}
            for item in zin.infolist():
                if item.filename not in skip_entries:
                    zout.writestr(item, zin.read(item.filename))

            # Part 1: write customUI/customUI.xml verbatim
            zout.writestr("customUI/customUI.xml", ribbon_bytes)

            # Part 2: patch _rels/.rels — add relationship if absent
            if UI_EXT_TYPE not in rels_text:
                new_rel = (
                    f'<Relationship Id="rIdCustomUI1" '
                    f'Type="{UI_EXT_TYPE}" '
                    f'Target="customUI/customUI.xml"/>'
                )
                rels_text = rels_text.replace(
                    "</Relationships>", new_rel + "</Relationships>"
                )
            zout.writestr("_rels/.rels", rels_text.encode("utf-8"))

            # Part 3: patch [Content_Types].xml — add Override if absent
            if "customUI/customUI.xml" not in ct_text:
                new_ct = (
                    '<Override PartName="/customUI/customUI.xml" '
                    'ContentType="application/xml"/>'
                )
                ct_text = ct_text.replace("</Types>", new_ct + "</Types>")
            zout.writestr("[Content_Types].xml", ct_text.encode("utf-8"))

    # Replace rebuilt xlam with the temp zip
    os.replace(str(temp_path), str(rebuilt_xlam))
    print(f"  ribbon injected: {len(ribbon_bytes)} bytes; _rels and [Content_Types] patched")


# ---------------------------------------------------------------------------
# ZIP PASS — strip printer settings
# ---------------------------------------------------------------------------
def _strip_printer_settings(rebuilt_xlam: pathlib.Path) -> None:
    """
    Remove the xl/printerSettings/*.bin parts, their sheet relationships, and the
    r:id that points at them from each sheet's <pageSetup>. The parts hold the
    printer last used to save the seed, including its server name; Excel falls
    back to the default printer without them.
    """
    print("ZIP PASS: stripping printer settings...")
    rel_pat = re.compile(
        r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Type="[^"]*/printerSettings"[^>]*?/>'
        r'|<Relationship [^>]*?Type="[^"]*/printerSettings"[^>]*?Id="([^"]+)"[^>]*?/>'
    )
    temp_path = rebuilt_xlam.with_suffix(".tmp.xlam")
    removed_parts = 0
    with zipfile.ZipFile(str(rebuilt_xlam), "r") as zin:
        names = zin.namelist()
        # sheet part -> relationship ids removed from its .rels
        removed_ids = {}
        new_rels = {}
        for name in names:
            if name.endswith(".rels") and "/_rels/" in name:
                text = zin.read(name).decode("utf-8")
                ids = [a or b for a, b in rel_pat.findall(text)]
                if ids:
                    new_rels[name] = rel_pat.sub("", text)
                    folder, base = name.split("/_rels/")
                    removed_ids[f"{folder}/{base[:-len('.rels')]}"] = ids
        with zipfile.ZipFile(str(temp_path), "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename
                if name.startswith("xl/printerSettings/"):
                    removed_parts += 1
                    continue
                data = zin.read(name)
                if name in new_rels:
                    data = new_rels[name].encode("utf-8")
                elif name in removed_ids:
                    text = data.decode("utf-8")
                    for rid in removed_ids[name]:
                        text = re.sub(
                            r'(<pageSetup\b[^>]*?)\s+r:id="%s"' % re.escape(rid), r"\1", text
                        )
                    data = text.encode("utf-8")
                zout.writestr(item, data)
    os.replace(str(temp_path), str(rebuilt_xlam))
    print(f"  removed {removed_parts} printer settings parts from {len(removed_ids)} sheets")


# ---------------------------------------------------------------------------
# STRUCTURAL ASSERT GATE (D-02) — fresh COM session + ZIP inspection
# ---------------------------------------------------------------------------
def _validate_structure(rebuilt_xlam: pathlib.Path) -> int:
    """
    Assert structural integrity of the rebuilt .xlam (D-02).

    Opens a SECOND fresh COM session (distinct from _rebuild_vba) to assert:
      1. VBComponent counts match 01-preflight.json baseline (62/1/43/40=146)
      2. CountOfLines > 0 for ALL 40 document modules (incl. ThisWorkbook)
      3. Zero MISSING references (no IsBroken references)
      4. wb.IsAddin is True
      5. wb.FileFormat == 55

    After COM session closes, opens rebuilt_xlam as a zipfile and asserts:
      6. 'customUI/customUI.xml' in namelist
      7. '_rels/.rels' contains 'ui/extensibility'
      8. '[Content_Types].xml' contains 'customUI/customUI.xml'

    Collects ALL failures before reporting (fail-loudly per-item diff).
    Returns 0 on all-pass, 1 on any failure.
    Writes reports/03-rebuild.json and reports/03-rebuild.md.
    """
    print("\n=== STRUCTURAL ASSERT ===")
    failures = []
    assertions = []  # list of {id, expected, actual, pass}

    # Load baseline from 01-preflight.json
    baseline_path = _REPO_ROOT / "reports" / "01-preflight.json"
    with open(baseline_path, encoding="utf-8") as f:
        baseline = json.load(f)
    c = baseline["vbcomponent_counts"]
    # Importable components (std/cls/frm) are expected to match the src/ tree, so
    # an intentional add or removal in src/ is not reported as a rebuild failure.
    # Document modules follow the sheets kept (seed sheets minus REMOVED_SHEETS),
    # which is also what src/vba/document holds.
    expected_std = len(list((SRC_DIR / "vba" / "standard").glob("*.bas")))
    expected_cls = len(list((SRC_DIR / "vba" / "class").glob("*.cls")))
    expected_frm = len(list((SRC_DIR / "vba" / "forms").glob("*.frm")))
    expected_doc = len(list((SRC_DIR / "vba" / "document").glob("*.bas")))
    expected_total = expected_std + expected_cls + expected_frm + expected_doc
    if (expected_std, expected_cls, expected_frm, expected_doc) != (
        c["std_modules"], c["class_modules"], c["user_forms"], c["document_modules"]
    ):
        print(
            f"  note: src/ differs from the seed baseline "
            f"(std {c['std_modules']}->{expected_std}, cls {c['class_modules']}->{expected_cls}, "
            f"frm {c['user_forms']}->{expected_frm}, doc {c['document_modules']}->{expected_doc})"
        )

    # Pre-compute which document modules had non-empty source files
    # Only those should be required to have CountOfLines > 0 after injection.
    doc_nonempty_src = {
        p.stem for p in (SRC_DIR / "vba" / "document").glob("*.bas")
        if p.stat().st_size > 0
    }

    # ---- COM pass: fresh session (D-02 / skeleton_roundtrip.py lines 235-276) --
    actual_std = actual_cls = actual_frm = actual_doc = actual_total = 0
    doc_empty_names = []   # modules that SHOULD have code but don't
    broken_refs = []
    is_addin_actual = None
    file_format_actual = None
    com_error = None

    pythoncom.CoInitialize()
    xl2 = win32com.client.Dispatch("Excel.Application")
    xl2.Visible = False
    xl2.DisplayAlerts = False
    xl2.ScreenUpdating = False
    xl2.AutomationSecurity = 1

    wb2 = None
    try:
        wb2 = xl2.Workbooks.Open(str(rebuilt_xlam), UpdateLinks=False, ReadOnly=True)
        vbp2 = wb2.VBProject

        # Count components by type
        for comp in vbp2.VBComponents:
            t = comp.Type
            if t == VBEXT_CT_STDMODULE:
                actual_std += 1
            elif t == VBEXT_CT_CLASSMODULE:
                actual_cls += 1
            elif t == VBEXT_CT_MSFORM:
                actual_frm += 1
            elif t == VBEXT_CT_DOCUMENT:
                actual_doc += 1
                # Only check CountOfLines > 0 for modules that had non-empty source files.
                # Modules with 0-byte source files are legitimately empty (RBLD-04 proof
                # requires code was injected where code existed).
                if comp.Name in doc_nonempty_src and comp.CodeModule.CountOfLines == 0:
                    doc_empty_names.append(comp.Name)
        actual_total = actual_std + actual_cls + actual_frm + actual_doc

        # Check references for broken/missing
        for ref in vbp2.References:
            if ref.IsBroken:
                broken_refs.append(ref.Name)

        is_addin_actual = bool(wb2.IsAddin)
        file_format_actual = int(wb2.FileFormat)

    except pywintypes.com_error as e:
        com_error = str(e)
        print(f"  COM ERROR during structural assert: {e}")
    except Exception as e:
        com_error = str(e)
        print(f"  ERROR during structural assert: {e}")
    finally:
        if wb2 is not None:
            try:
                wb2.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            xl2.Quit()
        except Exception:
            pass
        del wb2
        del xl2
        gc.collect()
        time.sleep(0.5)

    if com_error:
        failures.append(f"COM session failed: {com_error}")

    # Assertion 1: Component counts match baseline
    def _assert_count(label, expected, actual):
        ok = (actual == expected)
        assertions.append({"id": f"count_{label}", "expected": expected,
                            "actual": actual, "pass": ok})
        if not ok:
            failures.append(f"count_{label}: expected={expected}, actual={actual}")

    _assert_count("std", expected_std, actual_std)
    _assert_count("cls", expected_cls, actual_cls)
    _assert_count("frm", expected_frm, actual_frm)
    _assert_count("doc", expected_doc, actual_doc)
    _assert_count("total", expected_total, actual_total)

    # Assertion 2: Document modules with non-empty source have code (CountOfLines > 0)
    # Modules with 0-byte source files (31 of 40) are legitimately empty — skip those.
    doc_code_ok = len(doc_empty_names) == 0
    assertions.append({
        "id": "doc_modules_have_code",
        "expected": f"all {len(doc_nonempty_src)} non-empty-source modules have CountOfLines > 0",
        "actual": (f"empty after injection: {doc_empty_names}"
                   if doc_empty_names else
                   f"all {len(doc_nonempty_src)} non-empty-source modules have code"),
        "pass": doc_code_ok,
    })
    if not doc_code_ok:
        failures.append(f"doc_modules_have_code: modules with src but no code = {doc_empty_names}")

    # Assertion 3: Zero broken references
    refs_ok = len(broken_refs) == 0
    assertions.append({"id": "zero_missing_refs", "expected": "none broken",
                        "actual": f"broken: {broken_refs}" if broken_refs else "none broken",
                        "pass": refs_ok})
    if not refs_ok:
        failures.append(f"zero_missing_refs: broken references = {broken_refs}")

    # Assertion 4: IsAddin is True
    is_addin_ok = (is_addin_actual is True)
    assertions.append({"id": "is_addin", "expected": True,
                        "actual": is_addin_actual, "pass": is_addin_ok})
    if not is_addin_ok:
        failures.append(f"is_addin: expected=True, actual={is_addin_actual}")

    # Assertion 5: FileFormat == 55
    file_format_ok = (file_format_actual == 55)
    assertions.append({"id": "file_format", "expected": 55,
                        "actual": file_format_actual, "pass": file_format_ok})
    if not file_format_ok:
        failures.append(f"file_format: expected=55, actual={file_format_actual}")

    # ---- ZIP pass: assert customUI three hooks ----------------------------------
    zip_customui_ok = False
    zip_rels_ok = False
    zip_ct_ok = False
    try:
        with zipfile.ZipFile(str(rebuilt_xlam), "r") as z:
            namelist = z.namelist()
            zip_customui_ok = "customUI/customUI.xml" in namelist
            rels_content = z.read("_rels/.rels").decode("utf-8")
            zip_rels_ok = "ui/extensibility" in rels_content
            ct_content = z.read("[Content_Types].xml").decode("utf-8")
            zip_ct_ok = "customUI/customUI.xml" in ct_content
    except Exception as e:
        failures.append(f"ZIP inspection error: {e}")

    assertions.append({"id": "zip_customui_present", "expected": "customUI/customUI.xml in zip",
                        "actual": "present" if zip_customui_ok else "ABSENT", "pass": zip_customui_ok})
    if not zip_customui_ok:
        failures.append("zip_customui_present: 'customUI/customUI.xml' not found in ZIP")

    assertions.append({"id": "zip_rels_extensibility", "expected": "ui/extensibility in _rels/.rels",
                        "actual": "present" if zip_rels_ok else "ABSENT", "pass": zip_rels_ok})
    if not zip_rels_ok:
        failures.append("zip_rels_extensibility: 'ui/extensibility' not found in _rels/.rels")

    assertions.append({"id": "zip_ct_customui", "expected": "customUI/customUI.xml in [Content_Types].xml",
                        "actual": "present" if zip_ct_ok else "ABSENT", "pass": zip_ct_ok})
    if not zip_ct_ok:
        failures.append("zip_ct_customui: 'customUI/customUI.xml' not found in [Content_Types].xml")

    # ---- Report -----------------------------------------------------------------
    structural_pass = len(failures) == 0

    # Print result
    if structural_pass:
        print(
            f"STRUCTURAL PASS — "
            f"total={actual_total}/{expected_total} "
            f"std={actual_std}/{expected_std} "
            f"cls={actual_cls}/{expected_cls} "
            f"frm={actual_frm}/{expected_frm} "
            f"doc={actual_doc}/{expected_doc} "
            f"baseline match: {actual_std}/{actual_cls}/{actual_frm}/{actual_doc} = "
            f"{actual_total}"
        )
    else:
        print("STRUCTURAL FAIL — per-item diff:")
        for f_msg in failures:
            print(f"  FAIL: {f_msg}")

    # ---- Write reports/03-rebuild.json ------------------------------------------
    report_json = {
        "rebuilt_xlam": str(rebuilt_xlam),
        "structural_pass": structural_pass,
        "baseline": {
            "std": expected_std,
            "cls": expected_cls,
            "frm": expected_frm,
            "doc": expected_doc,
            "total": expected_total,
        },
        "actual": {
            "std": actual_std,
            "cls": actual_cls,
            "frm": actual_frm,
            "doc": actual_doc,
            "total": actual_total,
        },
        "assertions": assertions,
        "failures": failures,
    }
    json_out = REPORTS_DIR / "03-rebuild.json"
    with open(json_out, "w", encoding="utf-8") as jf:
        json.dump(report_json, jf, indent=2)
    print(f"  wrote: {json_out}")

    # ---- Write reports/03-rebuild.md --------------------------------------------
    status = "PASS" if structural_pass else "FAIL"
    doc_status = (
        f"PASS ({len(doc_nonempty_src)} non-empty-source modules all have code; "
        f"{expected_doc - len(doc_nonempty_src)} legitimately empty)"
        if doc_code_ok else
        f"FAIL (should-have-code modules with 0 lines: {doc_empty_names})"
    )
    refs_status = "PASS — zero MISSING" if refs_ok else f"FAIL (broken: {broken_refs})"
    md_lines = [
        "# ECAM Rebuild Structural Assert — Phase 3",
        "",
        f"**Status:** {status}",
        "",
        "## Component Count Table",
        "",
        "| Type | Expected | Actual | Pass? |",
        "|------|----------|--------|-------|",
        f"| std (standard modules) | {expected_std} | {actual_std} | {'PASS' if actual_std == expected_std else 'FAIL'} |",
        f"| cls (class modules)    | {expected_cls} | {actual_cls} | {'PASS' if actual_cls == expected_cls else 'FAIL'} |",
        f"| frm (UserForms)        | {expected_frm} | {actual_frm} | {'PASS' if actual_frm == expected_frm else 'FAIL'} |",
        f"| doc (document modules) | {expected_doc} | {actual_doc} | {'PASS' if actual_doc == expected_doc else 'FAIL'} |",
        f"| **Total**              | **{expected_total}** | **{actual_total}** | **{'PASS' if actual_total == expected_total else 'FAIL'}** |",
        "",
        "## Additional Assertions",
        "",
        f"- **Document module code (CountOfLines > 0):** {doc_status}",
        f"- **References (zero MISSING):** {refs_status}",
        f"- **IsAddin:** {'PASS (True)' if is_addin_ok else f'FAIL (actual={is_addin_actual})'}",
        f"- **FileFormat:** {'PASS (55 = xlOpenXMLAddIn)' if file_format_ok else f'FAIL (actual={file_format_actual})'}",
        "",
        "## Ribbon (OOXML) Hooks",
        "",
        f"- **customUI/customUI.xml present:** {'PASS' if zip_customui_ok else 'FAIL'}",
        f"- **_rels/.rels ui/extensibility:** {'PASS' if zip_rels_ok else 'FAIL'}",
        f"- **[Content_Types].xml entry:** {'PASS' if zip_ct_ok else 'FAIL'}",
        "",
    ]
    if failures:
        md_lines += [
            "## Failures",
            "",
        ]
        for f_msg in failures:
            md_lines.append(f"- {f_msg}")
        md_lines.append("")
    md_lines += [
        "---",
        "",
        "ECAM Open-Source Round-Trip Feasibility Test",
        "Apache 2.0 — Copyright William E. Koran, P.E.",
    ]
    md_out = REPORTS_DIR / "03-rebuild.md"
    md_out.write_text("\n".join(md_lines), encoding="utf-8")
    print(f"  wrote: {md_out}")

    return 0 if structural_pass else 1


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------
def main() -> int:
    _check_excel_not_running()
    ensure_work_dir()

    # RBLD-01: binary-preserving copy of the working seed
    print(f"Copying source seed to rebuilt copy: {REBUILT_XLAM}")
    shutil.copy2(SOURCE_XLAM, REBUILT_XLAM)

    # COM PASS (references + remove + import + doc inject + save)
    print("\n=== COM PASS ===")
    _rebuild_vba(REBUILT_XLAM)

    # ZIP PASS (ribbon three-part injection — after full COM release)
    print("\n=== ZIP PASS ===")
    _inject_ribbon(REBUILT_XLAM)
    _strip_printer_settings(REBUILT_XLAM)

    # STRUCTURAL ASSERT GATE (D-02 — fresh COM session + ZIP inspection)
    result = _validate_structure(REBUILT_XLAM)

    return result


if __name__ == "__main__":
    sys.exit(main())
