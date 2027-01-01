"""Recalculate the workbooks in LibreOffice and compare every formula result.

    python tests/check_with_libreoffice.py

For both blank templates (English and Arabic Field Guide) and both examples,
LibreOffice's result for every formula cell must match the value build_kit.py
stored (calculated in Python). The templates check against today's date, so
their As-of cell on Summary is set to the date build_kit.py used first.

Needs LibreOffice (soffice).
"""

from __future__ import annotations

import datetime as dt
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))

import build_kit  # noqa: E402


def recalc(path: Path) -> None:
    out = subprocess.run([sys.executable, str(ROOT / "tests" / "lo_recalc.py"), str(path), "180"],
                         capture_output=True, text=True)
    if out.returncode != 0 or '"error"' in out.stdout:
        raise SystemExit(f"recalc failed for {path}: {out.stdout} {out.stderr}")
    if '"errors_found"' in out.stdout:
        raise SystemExit(f"formula errors in {path}: {out.stdout}")


def norm(v):
    if v is None or v == "":
        return ""
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, dt.datetime):
        return (v.date() - build_kit.EPOCH).days
    if isinstance(v, dt.date):
        return (v - build_kit.EPOCH).days
    if isinstance(v, float):
        return round(v, 9)
    return v


def formula_values(path: Path) -> dict:
    f = openpyxl.load_workbook(path)
    v = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for ws in f.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f":
                    out[(ws.title, c.coordinate)] = norm(v[ws.title][c.coordinate].value)
    return out


def compare(name: str, src: Path, tmp: Path, asof: dt.date | None = None) -> int:
    expected = formula_values(src)
    work = tmp / src.name
    shutil.copy(src, work)
    if asof:
        wb = openpyxl.load_workbook(work)
        wb["Summary"]["B6"] = dt.datetime.combine(asof, dt.time())
        wb.save(work)
    recalc(work)
    got = openpyxl.load_workbook(work, data_only=True)
    bad = []
    for (sheet, ref), exp in expected.items():
        val = norm(got[sheet][ref].value)
        if isinstance(exp, (int, float)) and isinstance(val, (int, float)):
            same = abs(exp - val) < 1e-9
        else:
            same = exp == val
        if not same:
            bad.append(f"{sheet}!{ref}: stored {exp!r}, LibreOffice {val!r}")
    if bad:
        print(f"{name}: {len(bad)} of {len(expected)} formulas differ:", *bad[:40], sep="\n  ")
        return 1
    print(f"{name}: all {len(expected)} formula results match LibreOffice")
    return 0


def main() -> int:
    if not (shutil.which("soffice") or shutil.which("libreoffice")):
        print("LibreOffice not found")
        return 1
    rc = 0
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        for lang, rel in build_kit.TEMPLATES.items():
            rc |= compare(f"template ({lang})", ROOT / rel, tmp, build_kit.TEMPLATE_ASOF)
        for n in ("water-plant", "factory"):
            rc |= compare(n, ROOT / "examples" / f"{n}.xlsx", tmp)
    return rc


if __name__ == "__main__":
    sys.exit(main())
