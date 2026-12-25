"""Recalculate the workbooks in LibreOffice and compare every formula result.

    python tests/check_with_libreoffice.py

1. For the blank template and both examples: LibreOffice's result for every
   formula cell must match the value build_kit.py stored (calculated in Python).
2. Paste pcap2inventory's demo assets.csv into the blank template's
   "Import pcap2inventory" sheet, recalculate, and compare with tools/p2i.py.

Needs LibreOffice (soffice).
"""

from __future__ import annotations

import csv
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
import p2i  # noqa: E402

TODAY_CELLS = {("Lists", "Z2"), ("Dashboard", "A2")}   # depend on TODAY() in the blank template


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


def compare(name: str, src: Path, tmp: Path, skip=frozenset()) -> int:
    expected = formula_values(src)
    work = tmp / src.name
    shutil.copy(src, work)
    recalc(work)
    got = openpyxl.load_workbook(work, data_only=True)
    bad = []
    for (sheet, ref), exp in expected.items():
        if (sheet, ref) in skip:
            continue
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


def check_import(tmp: Path) -> int:
    src = ROOT / "tests" / "data" / "pcap2inventory-demo-assets.csv"
    text = src.read_text(encoding="utf-8")
    work = tmp / "import.xlsx"
    shutil.copy(ROOT / "kit" / "ot-asset-register.xlsx", work)
    wb = openpyxl.load_workbook(work)
    ws = wb["Import pcap2inventory"]
    for r, row in enumerate(csv.reader(text.lstrip("\ufeff").splitlines()), start=6):
        for c, val in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=val)
    wb.save(work)
    recalc(work)
    got = openpyxl.load_workbook(work, data_only=True)["Import pcap2inventory"]
    expected = p2i.convert(text)
    bad = []
    for i, exp in enumerate(expected):
        r = 7 + i
        for j, col in enumerate(build_kit.COLS):
            k = col["key"]
            if k not in exp:
                continue
            want = norm(exp[k]) if exp[k] is not None else ""
            have = norm(got.cell(row=r, column=29 + j).value)
            if isinstance(want, float) and isinstance(have, (int, float)):
                ok = abs(want - have) < 1e-9
            else:
                ok = want == have
            if not ok:
                bad.append(f"row {r} {k}: expected {want!r}, LibreOffice {have!r}")
    extra = norm(got.cell(row=7 + len(expected), column=29).value)
    if extra != "":
        bad.append(f"row {7 + len(expected)} should be empty, got {extra!r}")
    if bad:
        print("import:", *bad[:40], sep="\n  ")
        return 1
    print(f"import: {len(expected)} pcap2inventory rows convert the same in LibreOffice and tools/p2i.py")
    return 0


def main() -> int:
    if not (shutil.which("soffice") or shutil.which("libreoffice")):
        print("LibreOffice not found")
        return 1
    rc = 0
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        rc |= compare("template", ROOT / "kit" / "ot-asset-register.xlsx", tmp, TODAY_CELLS)
        for n in ("water-plant", "factory"):
            rc |= compare(n, ROOT / "examples" / f"{n}.xlsx", tmp)
        rc |= check_import(tmp)
    return rc


if __name__ == "__main__":
    sys.exit(main())
