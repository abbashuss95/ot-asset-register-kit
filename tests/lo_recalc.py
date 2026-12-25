"""Recalculate an .xlsx in LibreOffice (headless) and overwrite it with the result.

    python tests/lo_recalc.py file.xlsx [timeout_seconds]

LibreOffice is told to recalculate every formula on load (OOXMLRecalcMode=0), then
saves the workbook again, so the stored values are LibreOffice's own results.
Prints {"status": "success"} or {"status": "errors_found", ...} or {"error": ...}.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse">
<value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse">
<value>0</value></prop></item>
</oor:items>
"""
ERRORS = ("#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#NULL!", "#NUM!", "#N/A", "Err:")


def main() -> None:
    src = Path(sys.argv[1]).resolve()
    timeout = int(sys.argv[2]) if len(sys.argv) > 2 else 60
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print(json.dumps({"error": "soffice not found"}))
        raise SystemExit(1)
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        profile = tmp / "profile" / "user"
        profile.mkdir(parents=True)
        (profile / "registrymodifications.xcu").write_text(XCU, encoding="utf-8")
        out = tmp / "out"
        cmd = [soffice, f"-env:UserInstallation={(tmp / 'profile').as_uri()}", "--headless", "--norestore",
               "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out), str(src)]
        try:
            subprocess.run(cmd, capture_output=True, timeout=timeout, check=False)
        except subprocess.TimeoutExpired:
            print(json.dumps({"error": "LibreOffice timed out"}))
            raise SystemExit(1) from None
        result = out / src.name
        if not result.exists():
            print(json.dumps({"error": "LibreOffice produced no file"}))
            raise SystemExit(1)
        shutil.copy(result, src)
    wb = openpyxl.load_workbook(src, data_only=True)
    found = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb.worksheets for row in ws.iter_rows()
             for c in row if isinstance(c.value, str) and c.value.startswith(ERRORS)]
    if found:
        print(json.dumps({"status": "errors_found", "total_errors": len(found), "cells": found[:50]}))
    else:
        print(json.dumps({"status": "success"}))


if __name__ == "__main__":
    main()
