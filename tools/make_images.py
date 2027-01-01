"""Renders the pictures in docs/images from the real kit files.

    python tools/make_images.py excel    # workbook pictures (needs LibreOffice, pdftoppm, ImageMagick)
    python tools/make_images.py web      # web page pictures (needs Node + tests/web/shoot.mjs setup)

People using the kit never need this. The workbook pictures come from the example
workbooks, printed by LibreOffice: one sheet area per picture, then cut to PNG.
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import build_kit  # noqa: E402
import checks  # noqa: E402
from kit_data import ROOT, example  # noqa: E402

OUT = ROOT / "docs" / "images"
# columns hidden on the inventory picture so the important ones fit
HIDE = ["D", "E", "F", "G", "I", "J", "M", "N", "P", "R", "S", "T", "U", "Y", "AA", "AC", "AD"]
SHEETS = ["Asset Inventory", "Zones", "Conduits", "Summary", "Action list", "Field Guide"]
SHOTS = {
    "excel-assets": ("water-plant", "Asset Inventory", "A1:AF26", HIDE),
    "excel-zones": ("water-plant", "Zones", "A1:K12", []),
    "excel-conduits": ("water-plant", "Conduits", "A1:J12", []),
    "excel-summary": ("water-plant", "Summary", "A1:C47", []),
    "excel-action-list": ("water-plant", "Action list", "A1:I18", []),
    "excel-field-guide": ("water-plant", "Field Guide", "A1:D27", []),
    "excel-field-guide-ar": ("factory", "Field Guide", "A1:D27", []),
}


def excel():
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    OUT.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        for name, (ex, sheet, area, hide) in SHOTS.items():
            reg = example(ex)
            x = tmp / f"{name}.xlsx"
            build_kit.build_workbook(x, reg, checks.settings_of(reg)["guide"], build_kit.EXAMPLE_TITLE[ex],
                                     shot={"sheet": sheet, "area": area, "hide": hide})
            subprocess.run([soffice, f"-env:UserInstallation={(tmp / 'p').as_uri()}", "--headless", "--norestore",
                            "--convert-to", "pdf", "--outdir", str(tmp), str(x)], check=True, capture_output=True)
            base = tmp / name
            page = str(SHEETS.index(sheet) + 1)
            subprocess.run(["pdftoppm", "-png", "-r", "130", "-f", page, "-l", page, "-singlefile",
                            str(tmp / f"{name}.pdf"), str(base)], check=True)
            subprocess.run(["convert", f"{base}.png", "-trim", "-bordercolor", "white", "-border", "12",
                            "-strip", str(OUT / f"{name}.png")], check=True)
            print("wrote", OUT / f"{name}.png")


if __name__ == "__main__":
    what = sys.argv[1] if len(sys.argv) > 1 else "excel"
    if what == "excel":
        excel()
    elif what == "web":
        subprocess.run(["node", str(ROOT / "tests" / "web" / "shoot.mjs")], check=True)
