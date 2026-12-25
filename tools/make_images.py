"""Renders the pictures in docs/images from the real kit files.

    python tools/make_images.py excel    # workbook pictures (needs LibreOffice, pdftoppm, ImageMagick)
    python tools/make_images.py web      # web page pictures (needs Node + tests/web/shoot.mjs setup)

People using the kit never need this. The workbook pictures come from the example
workbooks, printed by LibreOffice: one sheet area per page, then cut to PNG.
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import build_kit  # noqa: E402
from kit_data import ROOT, example  # noqa: E402

OUT = ROOT / "docs" / "images"
L = build_kit.L
# columns to hide on the Assets picture so the important ones fit
HIDE = [L[k] for k in ("status", "function", "vendor", "model", "firmware", "ip", "mac", "protocols", "location",
                       "safety", "maintainer", "passwords", "logs", "backup_date", "vulns", "source", "verified",
                       "notes", "otcc", "review_due")]
SHOTS = {
    "excel-start": ("water-plant", "Start", "B1:D32", []),
    "excel-assets": ("water-plant", "Assets", f"A1:{L['issues']}26", HIDE),
    "excel-zones": ("water-plant", "Zones", "A1:L12", []),
    "excel-conduits": ("water-plant", "Conduits", "A1:L12", []),
    "excel-dashboard": ("water-plant", "Dashboard", "A1:O59", []),
    "excel-action-list": ("water-plant", "Action list", "A1:I22", []),
    "excel-otcc": ("water-plant", "OTCC", "A1:I22", []),
    "excel-assets-ar": ("factory", "Assets", f"A1:{L['issues']}26", HIDE),
}
ORDER = ["Start", "Assets", "Zones", "Conduits", "Dashboard", "Action list", "OTCC", "Checks", "Asset types",
         "Purdue model", "Change log", "Import pcap2inventory", "Glossary", "About"]


def excel():
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    OUT.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        for ex in ("water-plant", "factory"):
            mine = {name: v for name, v in SHOTS.items() if v[0] == ex}
            spec = {v[1]: {"area": v[2], "hide": v[3]} for v in mine.values()}
            x = tmp / f"{ex}.xlsx"
            build_kit.build_workbook(x, example(ex), shots=spec)
            subprocess.run([soffice, f"-env:UserInstallation={(tmp / 'p').as_uri()}", "--headless", "--norestore",
                            "--convert-to", "pdf", "--outdir", str(tmp), str(x)], check=True, capture_output=True)
            pdf = tmp / f"{ex}.pdf"
            for name, (_, sheet, _, _) in mine.items():
                page = ORDER.index(sheet) + 1
                base = tmp / f"{name}"
                subprocess.run(["pdftoppm", "-png", "-r", "130", "-f", str(page), "-l", str(page), "-singlefile",
                                str(pdf), str(base)], check=True)
                subprocess.run(["convert", f"{base}.png", "-trim", "-bordercolor", "white", "-border", "12",
                                "-strip", str(OUT / f"{name}.png")], check=True)
                print("wrote", OUT / f"{name}.png")
        # Import sheet with pcap2inventory's demo CSV pasted in
        x = tmp / "import.xlsx"
        build_kit.build_workbook(x, None, shots={"Import pcap2inventory": {"area": "AC5:AN18", "hide": []}})
        imp = _paste_import_demo(x)
        subprocess.run([soffice, f"-env:UserInstallation={(tmp / 'p').as_uri()}", "--headless", "--norestore",
                        "--convert-to", "pdf", "--outdir", str(tmp), str(imp)], check=True, capture_output=True)
        page = ORDER.index("Import pcap2inventory") + 1
        subprocess.run(["pdftoppm", "-png", "-r", "130", "-f", str(page), "-l", str(page), "-singlefile",
                        str(imp.with_suffix(".pdf")), str(tmp / "imp")], check=True)
        subprocess.run(["convert", str(tmp / "imp.png"), "-trim", "-bordercolor", "white", "-border", "12", "-strip",
                        str(OUT / "excel-import.png")], check=True)
        print("wrote", OUT / "excel-import.png")


def _paste_import_demo(path: Path):
    """Put pcap2inventory's demo CSV into the Import sheet (values only), for the picture."""
    import csv

    import openpyxl  # noqa: F401  (xlsxwriter files can't be edited; rebuild the sheet cells via a second workbook)
    # The import sheet's formulas only need the pasted text. We write it with LibreOffice-compatible
    # openpyxl into a copy, which drops charts, so this copy is used for the Import picture only.
    wb = openpyxl.load_workbook(path)
    ws = wb["Import pcap2inventory"]
    text = (ROOT / "tests" / "data" / "pcap2inventory-demo-assets.csv").read_text(encoding="utf-8")
    for r, row in enumerate(csv.reader(text.lstrip("\ufeff").splitlines()), start=6):
        for c, val in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=val)
    imp = path.with_name("import-" + path.name)
    wb.save(imp)
    return imp


if __name__ == "__main__":
    what = sys.argv[1] if len(sys.argv) > 1 else "excel"
    if what == "excel":
        excel()
