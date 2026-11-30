"""Check that every formula in the processed workbook really computes its saved result.

    python pipeline/verify_workbook.py site/data/Inventory_Analysis.xlsx

The workbook is written with each formula's result already filled in (computed in Python).
This script recalculates a copy with LibreOffice and compares every formula cell:
  - any Excel error (#NAME?, #VALUE!, #REF!, #DIV/0!, #N/A ...) fails the check
  - any value that differs from the saved result fails the check
It needs LibreOffice (`soffice`) on the PATH; the GitHub Action installs it.
Exit code 0 = all formulas verified, 1 = problems found, 2 = could not run LibreOffice.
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


def recalculate_copy(src: Path, work: Path) -> Path:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) is not installed or not on PATH")
    profile = work / "profile"
    url = profile.as_uri()
    subprocess.run([soffice, "--headless", "--terminate_after_init", f"-env:UserInstallation={url}"],
                   check=True, capture_output=True, timeout=180)
    basic = profile / "user" / "basic" / "Standard"
    basic.mkdir(parents=True, exist_ok=True)
    (basic / "Module1.xba").write_text(MACRO, encoding="utf-8")
    if not (basic / "script.xlb").exists():
        (basic / "script.xlb").write_text(LIBRARY, encoding="utf-8")
    # Give LibreOffice a copy with NO saved results (openpyxl keeps formulas but drops cached
    # values), so every value it returns must come from its own calculation.
    copy = work / src.name
    stripped = openpyxl.load_workbook(src)
    stripped.save(copy)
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


def compare(original: Path, recalculated: Path) -> tuple[int, list[str]]:
    formulas_wb = openpyxl.load_workbook(original)
    saved_wb = openpyxl.load_workbook(original, data_only=True)
    calc_wb = openpyxl.load_workbook(recalculated, data_only=True)
    problems, checked = [], 0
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
                    problems.append(f"{where}: {got}  formula {cell.value[:120]}")
                    continue
                if isinstance(saved, (int, float)) and isinstance(got, (int, float)):
                    ok = math.isclose(float(saved), float(got), rel_tol=1e-9, abs_tol=1e-6)
                else:
                    ok = str(saved) == str(got)
                if not ok:
                    problems.append(f"{where}: saved {saved!r} but formula gives {got!r}  formula {cell.value[:120]}")
    return checked, problems


def main() -> int:
    if len(sys.argv) != 2:
        print(__doc__)
        return 2
    src = Path(sys.argv[1]).resolve()
    with tempfile.TemporaryDirectory(prefix="verify-xlsx-") as tmp:
        try:
            recalculated = recalculate_copy(src, Path(tmp))
        except (RuntimeError, subprocess.SubprocessError, OSError) as exc:
            print(f"Could not recalculate with LibreOffice: {exc}", file=sys.stderr)
            return 2
        checked, problems = compare(src, recalculated)
    if problems:
        print(f"FAILED: {len(problems)} of {checked} formulas do not match their saved results:")
        for p in problems[:50]:
            print("  " + p)
        if len(problems) > 50:
            print(f"  ... and {len(problems) - 50} more")
        return 1
    print(f"OK: all {checked} formulas recalculate to their saved results (LibreOffice).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
