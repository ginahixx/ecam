"""
inspect.py — Scripted COM + ZIP inspection of the ECAM .xlam.

Performs a COM pass (component counts, lock status, references, macro entry
points) followed by a ZIP pass (ribbon schema, digital-signature presence).
Writes reports/01-preflight.json and reports/01-preflight.md.

Run from repo root:
    .venv\\Scripts\\python.exe scripts\\inspect.py

Exit codes:
    0 — no hard blockers, inspection complete
    1 — pre-flight guard: Excel already running (close all instances first)
    2 — HARD BLOCKER detected (VBA locked or AccessVBOM not trusted)

ECAM Open-Source Round-Trip Feasibility Test
Apache 2.0 — Copyright William E. Koran, P.E.
"""

import gc
import json
import pathlib
import re
import shutil
import subprocess
import sys
import time
import zipfile

# ---------------------------------------------------------------------------
# sys.path patch — must run BEFORE any win32com import.
#
# Problem: when Python runs "scripts/inspect.py" directly, it inserts
# "scripts/" into sys.path[0].  The stdlib module 'inspect' is then shadowed
# by THIS file, causing win32com → traceback → _colorize → dataclasses to
# fail with "module 'inspect' has no attribute 'signature'".
#
# Fix: remove every path entry that resolves to the scripts/ directory, then
# insert the repo root so "from scripts._comlib import …" still works.
# ---------------------------------------------------------------------------
_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
_REPO_ROOT = _SCRIPT_DIR.parent

# Strip scripts/ (or any path resolving to it) from sys.path
sys.path = [p for p in sys.path if pathlib.Path(p).resolve() != _SCRIPT_DIR]

# Ensure repo root is on the path (needed for "from scripts._comlib import …")
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from scripts._comlib import (
    REPORTS_DIR,
    SOURCE_XLAM,
    WORKING_XLAM,
    ensure_work_dir,
)

import win32com.client  # noqa: E402  (after sys.path patch)
import pythoncom  # noqa: E402
import pywintypes  # noqa: E402


# ---------------------------------------------------------------------------
# PRE-FLIGHT GUARD (Pitfall 1): abort if Excel is already running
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
# COM PASS helpers
# ---------------------------------------------------------------------------
def _com_inspect(working_xlam: pathlib.Path) -> dict:
    """
    Open the working xlam via COM (ReadOnly), enumerate VBProject properties,
    then release Excel fully before returning.

    Returns a dict with keys:
        vba_project, vbcomponent_counts, references, macro_entry_points, hard_blocker
    """
    result = {
        "vba_project": {},
        "vbcomponent_counts": {},
        "references": [],
        "macro_entry_points": [],
        "hard_blocker": None,
    }

    pythoncom.CoInitialize()
    xl = win32com.client.Dispatch("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    xl.AutomationSecurity = 1  # msoAutomationSecurityLow — suppress macro security dialogs

    wb = xl.Workbooks.Open(str(working_xlam), UpdateLinks=False, ReadOnly=True)

    try:
        # ---- LOCK CHECK FIRST (Mechanics 4) ---------------------------------
        try:
            vbp = wb.VBProject
            prot = vbp.Protection  # readable even when locked; 0=none, 1=locked
        except pywintypes.com_error as e:
            err_code = e.args[0] if e.args else None
            err_str = str(e.args)
            if err_code == -2147352567 or "1004" in err_str:
                result["hard_blocker"] = "ACCESSVBOM_NOT_TRUSTED"
            elif err_code == -2146777999 or "50289" in err_str:
                result["hard_blocker"] = "VBA_PROJECT_PASSWORD_LOCKED"
            else:
                result["hard_blocker"] = f"UNKNOWN_COM_ERROR: {e}"
            result["vba_project"] = {
                "name": None,
                "protection": None,
                "accessible": False,
            }
            return result

        proj_name = None
        try:
            proj_name = vbp.Name
        except Exception:
            pass

        result["vba_project"] = {
            "name": proj_name,
            "protection": int(prot),
            "accessible": prot == 0,
        }

        if prot == 1:  # vbext_pp_locked
            result["hard_blocker"] = "VBA_PROJECT_PASSWORD_LOCKED"
            return result

        # ---- COMPONENT COUNTS (Mechanics 3) ---------------------------------
        VBEXT_CT_STDMODULE = 1
        VBEXT_CT_CLASSMODULE = 2
        VBEXT_CT_MSFORM = 3
        VBEXT_CT_DOCUMENT = 100

        buckets = {
            VBEXT_CT_STDMODULE: [],
            VBEXT_CT_CLASSMODULE: [],
            VBEXT_CT_MSFORM: [],
            VBEXT_CT_DOCUMENT: [],
            "other": [],
        }

        for comp in vbp.VBComponents:
            t = comp.Type
            name = comp.Name
            try:
                lines = comp.CodeModule.CountOfLines
            except Exception:
                lines = 0
            entry = {"name": name, "lines": lines}
            if t in buckets:
                buckets[t].append(entry)
            else:
                entry["type"] = t
                buckets["other"].append(entry)

        std_list = buckets[VBEXT_CT_STDMODULE]
        cls_list = buckets[VBEXT_CT_CLASSMODULE]
        frm_list = buckets[VBEXT_CT_MSFORM]
        doc_list = buckets[VBEXT_CT_DOCUMENT]
        oth_list = buckets["other"]

        result["vbcomponent_counts"] = {
            "std_modules": len(std_list),
            "class_modules": len(cls_list),
            "user_forms": len(frm_list),
            "document_modules": len(doc_list),
            "other": len(oth_list),
            "total": len(std_list) + len(cls_list) + len(frm_list) + len(doc_list) + len(oth_list),
            "std_modules_names": [c["name"] for c in std_list],
            "class_modules_names": [c["name"] for c in cls_list],
            "user_forms_names": [c["name"] for c in frm_list],
            "document_modules_names": [c["name"] for c in doc_list],
            "std_modules_detail": std_list,
            "class_modules_detail": cls_list,
            "user_forms_detail": frm_list,
            "document_modules_detail": doc_list,
        }

        # ---- REFERENCES (all, flag built-in) --------------------------------
        refs = []
        try:
            for ref in vbp.References:
                try:
                    fullpath = ref.FullPath
                except Exception:
                    fullpath = None
                refs.append({
                    "name": ref.Name,
                    "description": ref.Description,
                    "guid": ref.GUID,
                    "major": ref.Major,
                    "minor": ref.Minor,
                    "builtin": bool(ref.BuiltIn),
                    "fullpath": fullpath,
                })
        except Exception as e:
            refs = [{"error": str(e)}]
        result["references"] = refs

        # ---- MACRO ENTRY POINTS (runtime COM scan — authoritative) ----------
        # Scans standard modules only (type 1 = vbext_ct_StdModule).
        # Excludes subs/functions in modules that declare "Option Private Module".
        # Excludes any declaration starting with "Private ".
        entry_points = []
        sub_pattern = re.compile(
            r"^(?:Public\s+)?(Sub|Function)\s+(\w+)\s*\(",
            re.IGNORECASE,
        )
        opt_private_pattern = re.compile(
            r"^\s*Option\s+Private\s+Module\b",
            re.IGNORECASE,
        )

        for comp in vbp.VBComponents:
            if comp.Type != VBEXT_CT_STDMODULE:
                continue
            mod_name = comp.Name
            try:
                cm = comp.CodeModule
                line_count = cm.CountOfLines
                if line_count == 0:
                    continue
                all_lines = cm.Lines(1, line_count)
            except Exception:
                continue

            lines_list = all_lines.splitlines()

            # Check for Option Private Module in the declarations section
            # (declarations are before the first Sub/Function/Property)
            in_declarations = True
            is_option_private = False
            for line in lines_list:
                stripped = line.strip()
                if opt_private_pattern.match(stripped):
                    is_option_private = True
                    break
                # Once we hit a Sub/Function/Property line we're past declarations
                if re.match(r"^(Public\s+|Private\s+|Friend\s+)?(Sub|Function|Property)\s+", stripped, re.IGNORECASE):
                    in_declarations = False
                    break
            if is_option_private:
                continue

            for line in lines_list:
                stripped = line.strip()
                # Skip blank lines and comments
                if not stripped or stripped.startswith("'"):
                    continue
                # Explicitly skip Private declarations
                if re.match(r"^Private\s+(Sub|Function)\s+", stripped, re.IGNORECASE):
                    continue
                # Also skip Friend declarations (not externally callable)
                if re.match(r"^Friend\s+(Sub|Function)\s+", stripped, re.IGNORECASE):
                    continue
                m = sub_pattern.match(stripped)
                if m:
                    kind = m.group(1).capitalize()  # Sub or Function
                    name = m.group(2)
                    entry_points.append({
                        "module": mod_name,
                        "name": name,
                        "kind": kind,
                    })

        result["macro_entry_points"] = entry_points
        result["macro_entry_points_note"] = (
            "OnAction_ECAM(IRibbonControl) is a centralized ribbon dispatcher — "
            "ribbon buttons are NOT directly Application.Run-able; "
            "use named sub entry points (SelectIntervalData, Automate, etc.) for Phase 4."
        )

    finally:
        # ---- RELEASE (Mechanics 8, Pitfall 2) --------------------------------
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
        time.sleep(0.5)  # let OS release file lock before ZIP pass

    return result


# ---------------------------------------------------------------------------
# ZIP PASS helpers (after COM release)
# ---------------------------------------------------------------------------
def _zip_inspect(working_xlam: pathlib.Path) -> dict:
    """
    Inspect the OOXML ZIP for ribbon schema and digital signature presence.
    Must be called AFTER the COM pass has fully released the file.
    """
    result = {}

    with zipfile.ZipFile(working_xlam) as z:
        names = z.namelist()

        # Ribbon schema detection
        if "customUI/customUI14.xml" in names:
            schema = "customUI14"
            part = "customUI/customUI14.xml"
        elif "customUI/customUI.xml" in names:
            schema = "customUI"
            part = "customUI/customUI.xml"
        else:
            schema = "NONE"
            part = None

        ribbon = {
            "schema": schema,
            "part": part,
        }

        if part:
            content = z.read(part).decode("utf-8")
            on_load = re.findall(r'onLoad="([^"]+)"', content)
            on_action = sorted(set(re.findall(r'onAction="([^"]+)"', content)))
            tab_count = len(re.findall(r"<tab\s", content))
            group_count = len(re.findall(r"<group\s", content))
            button_count = len(re.findall(r"<button\s", content))
            ribbon.update({
                "onLoad": on_load,
                "onAction": on_action,
                "tab_count": tab_count,
                "group_count": group_count,
                "button_count": button_count,
            })

        result["ribbon"] = ribbon

        # OOXML-level digital signature check
        has_ooxml_sig = any("_xmlsignatures" in n.lower() for n in names)
        result["signature"] = {
            "ooxml_level": "PRESENT" if has_ooxml_sig else "ABSENT",
            "vba_project_level": (
                "CHECK MANUALLY — VBE > Tools > Digital Signature"
            ),
        }

        # Ribbon relationship presence in _rels/.rels
        try:
            rels_content = z.read("_rels/.rels").decode("utf-8")
            ribbon_rel = "ui/extensibility" in rels_content
        except Exception:
            ribbon_rel = False
        result["ribbon"]["relationship_present"] = ribbon_rel

    return result


# ---------------------------------------------------------------------------
# Markdown renderer (Task 2)
# ---------------------------------------------------------------------------
def render_markdown(report: dict) -> str:
    """
    Render the human-readable feasibility report from the in-memory report dict.
    No second COM/ZIP pass — pure formatting of data already collected.
    """
    lines = []

    # Title
    lines.append("# ECAM Pre-flight Inspection — v6r7_2026-06-03\n")
    lines.append(f"- **Source file:** `{report.get('source_file', '')}`")
    lines.append(f"- **Working copy:** `{report.get('working_copy', '')}`")
    lines.append("")

    # 1. AccessVBOM Prerequisite
    lines.append("## AccessVBOM Prerequisite (PREP-02)\n")
    av = report.get("accessvbom", {})
    lines.append(f"- **Key path:** `{av.get('key_path', '')}`")
    lines.append(f"- **Before:** {av.get('before', 'N/A')}")
    lines.append(f"- **After:** {av.get('after', 'N/A')}")
    lines.append(f"- **Stuck (confirmed = 1):** {av.get('stuck', False)}")
    lines.append(f"- **GPO HKCU present:** {av.get('gpo_hkcu_present', False)}")
    lines.append(f"- **GPO HKLM present:** {av.get('gpo_hklm_present', False)}")
    av_hb = av.get("hard_blocker")
    if av_hb:
        lines.append(f"- **Hard blocker:** `{av_hb}`")
    else:
        lines.append("- **Hard blocker:** None")
    lines.append("")

    # 2. VBA Project
    lines.append("## VBA Project\n")
    vp = report.get("vba_project", {})
    lines.append(f"- **Name:** {vp.get('name', 'N/A')}")
    prot = vp.get("protection")
    if prot == 0:
        prot_str = "0 (vbext_pp_none) — NOT locked"
    elif prot == 1:
        prot_str = "1 (vbext_pp_locked) — LOCKED"
    elif prot is None:
        prot_str = "N/A"
    else:
        prot_str = str(prot)
    lines.append(f"- **Lock status (Protection):** {prot_str}")
    lines.append(f"- **Accessible:** {vp.get('accessible', False)}")
    lines.append("")

    # 3. VBComponent Counts
    lines.append("## VBComponent Counts (PREP-01 baseline)\n")
    vc = report.get("vbcomponent_counts", {})
    lines.append("| Type | Count |")
    lines.append("|------|-------|")
    lines.append(f"| Standard modules (.bas) | {vc.get('std_modules', 0)} |")
    lines.append(f"| Class modules (.cls) | {vc.get('class_modules', 0)} |")
    lines.append(f"| UserForms (.frm) | {vc.get('user_forms', 0)} |")
    lines.append(f"| Document modules (sheets + ThisWorkbook) | {vc.get('document_modules', 0)} |")
    lines.append(f"| Other | {vc.get('other', 0)} |")
    lines.append(f"| **Total** | **{vc.get('total', 0)}** |")
    lines.append("")
    lines.append(
        "> This total is the **Phase 2 export baseline**: "
        "Phase 2 asserts `exported component count == baseline`."
    )
    lines.append("")

    # 4. External Library References
    lines.append("## External Library References\n")
    refs = report.get("references", [])
    external = [r for r in refs if not r.get("builtin", True)]
    if external:
        lines.append("| Name | GUID | Version | Full Path |")
        lines.append("|------|------|---------|-----------|")
        for r in external:
            fp = r.get("fullpath") or ""
            lines.append(
                f"| {r.get('name','')} | `{r.get('guid','')}` "
                f"| {r.get('major','')}.{r.get('minor','')} | {fp} |"
            )
    else:
        lines.append("No external (non-built-in) references found, or references list unavailable.")
    lines.append("")

    # 5. Ribbon
    lines.append("## Ribbon\n")
    rib = report.get("ribbon", {})
    lines.append(f"- **Schema:** `{rib.get('schema', 'N/A')}` (part: `{rib.get('part', 'N/A')}`)")
    lines.append(f"- **Tabs:** {rib.get('tab_count', 'N/A')}")
    lines.append(f"- **Groups:** {rib.get('group_count', 'N/A')}")
    lines.append(f"- **Buttons:** {rib.get('button_count', 'N/A')}")
    on_load = rib.get("onLoad", [])
    on_action = rib.get("onAction", [])
    lines.append(f"- **onLoad callbacks:** {', '.join(on_load) if on_load else 'None'}")
    lines.append(f"- **onAction callbacks:** {', '.join(on_action) if on_action else 'None'}")
    lines.append(
        f"- **Ribbon relationship in `_rels/.rels`:** {rib.get('relationship_present', False)}"
    )
    lines.append("")

    # 6. Digital Signature
    lines.append("## Digital Signature\n")
    sig = report.get("signature", {})
    lines.append(f"- **OOXML level:** {sig.get('ooxml_level', 'N/A')}")
    lines.append("")
    lines.append(
        "> **Manual confirmation required:** "
        "The VBA project-level digital signature and the VBE lock-icon "
        "cannot be read programmatically via the VBIDE extensibility API. "
        "Open the file in Excel, launch VBE (Alt+F11), then check: "
        "**Tools > Digital Signature** (VBA project signature) "
        "and look for the lock icon in the Project Explorer (lock status). "
        "(D-05 manual note)"
    )
    lines.append("")

    # 7. Named Public Macro Entry Points
    lines.append("## Named Public Macro Entry Points (for Phase 4)\n")
    eps = report.get("macro_entry_points", [])
    if eps:
        lines.append("| Module | Name | Kind |")
        lines.append("|--------|------|------|")
        for ep in eps:
            lines.append(f"| `{ep['module']}` | `{ep['name']}` | {ep['kind']} |")
    else:
        lines.append("No public entry points found (or scan was skipped due to a hard blocker).")
    lines.append("")
    note = report.get("macro_entry_points_note", "")
    if note:
        lines.append(f"> **Phase 4 caveat:** {note}")
        lines.append("")

    # 8. HARD BLOCKER — MUST ALWAYS BE PRESENT
    lines.append("## HARD BLOCKER\n")
    hb = report.get("hard_blocker")
    if hb is None:
        lines.append(
            "None — not blocked. "
            "Both pre-flight gates passed (VBA project unlocked; AccessVBOM = 1)."
        )
    else:
        lines.append(f"**BLOCKER CODE:** `{hb}`\n")
        lines.append(
            "The phase has been stopped per D-09. No workaround attempts. "
            "The hard blocker is recorded as evidence in the JSON sidecar. "
            "Resolve the blocker before proceeding to Phase 2."
        )
        if hb == "VBA_PROJECT_PASSWORD_LOCKED":
            lines.append(
                "\nThe VBA project is password-protected. `VBProject.Protection == 1` "
                "(vbext_pp_locked). VBComponents enumeration, export, and import are "
                "all blocked until the password is removed."
            )
        elif hb == "ACCESSVBOM_NOT_TRUSTED":
            lines.append(
                "\nProgrammatic VBA access is not trusted. "
                "`AccessVBOM` registry key may not be set or may be suppressed by GPO. "
                "Run `scripts/setup_accessvbom.py` and re-inspect."
            )
    lines.append("")

    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> int:
    # Pre-flight guard
    _check_excel_not_running()

    # Prepare work directories
    ensure_work_dir()

    # LOCAL COPY (D-11): all COM/ZIP operations run on the copy
    print(f"Copying source to working copy: {WORKING_XLAM}")
    shutil.copy2(SOURCE_XLAM, WORKING_XLAM)

    # Load AccessVBOM state from Plan 01 sidecar
    accessvbom_json = REPORTS_DIR / "01-preflight.accessvbom.json"
    with open(accessvbom_json, encoding="utf-8") as f:
        accessvbom_state = json.load(f)

    # COM PASS
    print("Running COM pass (open workbook, enumerate VBProject)...")
    com_data = _com_inspect(WORKING_XLAM)

    # Assemble report (pre-ZIP)
    report = {
        "source_file": str(SOURCE_XLAM),
        "working_copy": str(WORKING_XLAM),
        "accessvbom": accessvbom_state,
        "vba_project": com_data["vba_project"],
        "vbcomponent_counts": com_data["vbcomponent_counts"],
        "references": com_data["references"],
        "macro_entry_points": com_data["macro_entry_points"],
        "macro_entry_points_note": com_data.get("macro_entry_points_note", ""),
        "ribbon": {},
        "signature": {},
        "manual_confirmations": [
            "VBA project digital signature — open VBE > Tools > Digital Signature to verify",
            "Lock icon in Project Explorer — verify no lock icon is shown in the VBE Project window",
        ],
        "hard_blocker": com_data["hard_blocker"],
    }

    if com_data["hard_blocker"] is None:
        # ZIP PASS (only after COM is fully released)
        print("Running ZIP pass (ribbon schema, signature)...")
        zip_data = _zip_inspect(WORKING_XLAM)
        report["ribbon"] = zip_data["ribbon"]
        report["signature"] = zip_data["signature"]
    else:
        print(f"HARD BLOCKER: {com_data['hard_blocker']} — skipping ZIP pass.")
        report["ribbon"] = {"schema": None, "note": "Skipped due to hard blocker"}
        report["signature"] = {"ooxml_level": "UNKNOWN", "note": "Skipped due to hard blocker"}

    # Write JSON sidecar
    json_out = REPORTS_DIR / "01-preflight.json"
    with open(json_out, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2)
    print(f"Wrote JSON: {json_out}")

    # Render Markdown (Task 2) — same in-memory data, no second pass
    md_text = render_markdown(report)
    md_out = REPORTS_DIR / "01-preflight.md"
    with open(md_out, "w", encoding="utf-8") as f:
        f.write(md_text)
    print(f"Wrote Markdown: {md_out}")

    # Summary to stdout
    hb = report.get("hard_blocker")
    if hb:
        print(f"\nHARD BLOCKER: {hb}")
        print("Inspection report written. Phase stops here per D-09.")
        return 2

    vc = report.get("vbcomponent_counts", {})
    print(
        f"\nInspection complete — "
        f"total={vc.get('total', '?')} "
        f"(std={vc.get('std_modules','?')}, "
        f"cls={vc.get('class_modules','?')}, "
        f"frm={vc.get('user_forms','?')}, "
        f"doc={vc.get('document_modules','?')})"
    )
    rib = report.get("ribbon", {})
    print(f"Ribbon schema: {rib.get('schema','?')}")
    print("No hard blockers. PREP-01 satisfied.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
