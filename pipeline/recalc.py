"""Recalculate the workbook's Excel formulas with LibreOffice.

Used by process.py (the website's numbers come from this recalculation), and on its own
to check a workbook:

    python pipeline/recalc.py data/Inventory_Analysis.xlsx

LibreOffice gets a copy with the formulas but WITHOUT any saved results, so every value it
returns comes from its own calculation. compare() then checks each formula's fresh result
against the result saved in the workbook, and reports Excel errors (#NAME?, #REF! ...).
"""
from __future__ import annotations

import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

MACRO = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
Sub RecalculateAndSave()
  ThisComponent.calculateAll()
  ThisComponent.store()
  ThisComponent.close(True)
End Sub
</script:module>"""

LIBRARY = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">
<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard" library:readonly="false" library:passwordprotected="false">
 <library:element library:name="Module1"/>
</library:library>"""

ERRORS = ("#NAME?", "#VALUE!", "#REF!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "Err:")
WINDOWS_PATHS = [r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]


def find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    return next((p for p in WINDOWS_PATHS if Path(p).exists()), None)


def recalculate_copy(src: Path, work: Path, soffice: str) -> Path:
    """Write a results-free copy of ``src`` into ``work``, let LibreOffice recalculate and save it."""
    profile = work / "profile"
    url = profile.as_uri()
    subprocess.run([soffice, "--headless", "--terminate_after_init", f"-env:UserInstallation={url}"],
                   check=True, capture_output=True, timeout=180)
    basic = profile / "user" / "basic" / "Standard"
    basic.mkdir(parents=True, exist_ok=True)
    (basic / "Module1.xba").write_text(MACRO, encoding="utf-8")
    if not (basic / "script.xlb").exists():
        (basic / "script.xlb").write_text(LIBRARY, encoding="utf-8")

    copy = work / src.name
    openpyxl.load_workbook(src).save(copy)  # keeps formulas, drops saved results
    before = copy.stat().st_mtime_ns
    subprocess.run(
        [soffice, "--headless", "--norestore", f"-env:UserInstallation={url}",
         "vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application", str(copy)],
        check=True, capture_output=True, timeout=300,
    )
    if copy.stat().st_mtime_ns == before:
        raise RuntimeError("LibreOffice did not save the recalculated copy (macro did not run)")
    return copy


def _norm(v):
    return "" if v is None else v


def compare(original: Path, recalculated: Path) -> tuple[int, list[str], list[str]]:
    """Return (formulas checked, formula errors, saved-vs-fresh mismatches)."""
    formulas_wb = openpyxl.load_workbook(original)
    saved_wb = openpyxl.load_workbook(original, data_only=True)
    calc_wb = openpyxl.load_workbook(recalculated, data_only=True)
    errors, mismatches, checked = [], [], 0
    for ws in formulas_wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                    continue
                checked += 1
                saved = _norm(saved_wb[ws.title][cell.coordinate].value)
                got = _norm(calc_wb[ws.title][cell.coordinate].value)
                where = f"{ws.title}!{cell.coordinate}"
                if isinstance(got, str) and got.startswith(ERRORS):
                    errors.append(f"{where}: {got}  formula {cell.value[:120]}")
                    continue
                if isinstance(saved, (int, float)) and isinstance(got, (int, float)):
                    ok = math.isclose(float(saved), float(got), rel_tol=1e-9, abs_tol=1e-6)
                else:
                    ok = str(saved) == str(got)
                if not ok:
                    mismatches.append(f"{where}: saved {saved!r}, formula gives {got!r}  formula {cell.value[:120]}")
    return checked, errors, mismatches


def main() -> int:
    if len(sys.argv) != 2:
        print(__doc__)
        return 2
    src = Path(sys.argv[1]).resolve()
    soffice = find_soffice()
    if not soffice:
        print("LibreOffice (soffice) is not installed or not on PATH", file=sys.stderr)
        return 2
    with tempfile.TemporaryDirectory(prefix="recalc-xlsx-") as tmp:
        try:
            recalculated = recalculate_copy(src, Path(tmp), soffice)
        except (RuntimeError, subprocess.SubprocessError, OSError) as exc:
            print(f"Could not recalculate with LibreOffice: {exc}", file=sys.stderr)
            return 2
        checked, errors, mismatches = compare(src, recalculated)
    for label, items in (("formula errors", errors), ("mismatches", mismatches)):
        if items:
            print(f"{len(items)} {label}:")
            for line in items[:50]:
                print("  " + line)
    if errors or mismatches:
        return 1
    print(f"OK: all {checked} formulas recalculate to their saved results (LibreOffice).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
