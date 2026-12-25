"""Fails if any printed page has text or lines touching (or cut at) a page edge.

    python tests/check_pdf_margins.py [file.pdf ...]

With no arguments it checks examples/*.pdf and the PDFs that LibreOffice prints
from the example workbooks with their own print settings. Each page is rendered
to an image (pdftoppm) and every edge must keep a white strip of at least
MIN_MM millimetres. Needs pdftoppm (poppler) and, for the workbooks, LibreOffice.
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DPI = 50
MIN_MM = 4.0


def pages(pdf: Path, tmp: Path) -> list[Path]:
    d = tmp / ("img-" + pdf.stem)
    d.mkdir(exist_ok=True)
    subprocess.run(["pdftoppm", "-gray", "-r", str(DPI), str(pdf), str(d / "p")], check=True)
    return sorted(d.glob("p-*.pgm"), key=lambda q: int(q.stem.split("-")[1]))


def read_pgm(path: Path):
    data = path.read_bytes()
    parts, i = [], 0
    while len(parts) < 4:                      # P5 width height maxval
        while data[i:i + 1].isspace():
            i += 1
        j = i
        while not data[j:j + 1].isspace():
            j += 1
        parts.append(data[i:j])
        i = j
    w, h = int(parts[1]), int(parts[2])
    return w, h, data[i + 1:]


def edge_gaps(path: Path):
    """White space (in mm) between each page edge and the nearest ink."""
    w, h, px = read_pgm(path)
    ink = [y * w + x for y in range(h) for x in range(w) if px[y * w + x] < 200]
    if not ink:
        return None
    xs = [i % w for i in ink]
    ys = [i // w for i in ink]
    mm = 25.4 / DPI
    return {"left": min(xs) * mm, "right": (w - 1 - max(xs)) * mm, "top": min(ys) * mm, "bottom": (h - 1 - max(ys)) * mm}


def edge_words(pdf: Path, n: int) -> list[str]:
    """Words whose box comes within MIN_MM of an edge, to say what is cut."""
    import re
    html = subprocess.run(["pdftotext", "-bbox", "-f", str(n), "-l", str(n), str(pdf), "-"], capture_output=True,
                          text=True).stdout
    page = re.search(r'<page width="([\d.]+)" height="([\d.]+)"', html)
    if not page:
        return []
    w, h = float(page.group(1)), float(page.group(2))
    lim = MIN_MM / 25.4 * 72
    out = []
    for m in re.finditer(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">(.*?)</word>', html):
        x1, y1, x2, y2 = (float(m.group(i)) for i in range(1, 5))
        if x1 < lim or y1 < lim or x2 > w - lim or y2 > h - lim:
            out.append(m.group(5))
    return out[:12]


def check(pdf: Path, tmp: Path) -> list[str]:
    bad = []
    for n, p in enumerate(pages(pdf, tmp), start=1):
        g = edge_gaps(p)
        if g is None:
            continue
        near = {k: round(v, 1) for k, v in g.items() if v < MIN_MM}
        if near:
            first = subprocess.run(["pdftotext", "-f", str(n), "-l", str(n), str(pdf), "-"], capture_output=True,
                                   text=True).stdout.strip().split("\n")[0][:60]
            bad.append(f"{pdf.name} page {n} ({first!r}): ink too close to the edge (mm) {near}; "
                       f"words at the edge: {edge_words(pdf, n)}")
            keep = ROOT / "pdf-check-failures"
            keep.mkdir(exist_ok=True)
            subprocess.run(["pdftoppm", "-png", "-r", "60", "-f", str(n), "-l", str(n), "-singlefile", str(pdf),
                            str(keep / f"{pdf.stem}-page{n}")], check=False)
    return bad


def workbook_pdfs(tmp: Path) -> list[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("LibreOffice not found: skipping the workbooks")
        return []
    out = []
    for name in ("water-plant", "factory"):
        src = ROOT / "examples" / f"{name}.xlsx"
        subprocess.run([soffice, f"-env:UserInstallation={(tmp / 'lo').as_uri()}", "--headless", "--norestore",
                        "--convert-to", "pdf", "--outdir", str(tmp), str(src)], check=True, capture_output=True)
        out.append(tmp / f"{name}.pdf")
    return out


def main(argv: list[str]) -> int:
    if not shutil.which("pdftoppm"):
        print("pdftoppm not found (install poppler-utils)")
        return 1
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        pdfs = [Path(a) for a in argv] or sorted((ROOT / "examples").glob("*.pdf")) + workbook_pdfs(tmp)
        bad, total = [], 0
        for pdf in pdfs:
            found = check(pdf, tmp)
            total += len(list((tmp / ("img-" + pdf.stem)).glob("p-*.pgm")))
            bad += found
    if bad:
        print(*bad, sep="\n")
        return 1
    print(f"{len(pdfs)} PDFs, {total} pages: every page keeps at least {MIN_MM} mm of white at each edge")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
