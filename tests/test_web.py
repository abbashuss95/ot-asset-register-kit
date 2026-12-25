"""Runs the web page in jsdom (Node) and compares it with tools/checks.py."""

from __future__ import annotations

import json
import shutil
import subprocess

import pytest

import checks
import p2i
from kit_data import EXAMPLE_NAMES, ROOT, example

pytestmark = pytest.mark.skipif(not shutil.which("node") or not (ROOT / "node_modules" / "jsdom").exists(),
                                reason="needs Node and `npm ci`")


@pytest.fixture(scope="module")
def page():
    out = subprocess.run(["node", "tests/web/run_web.mjs", "kit/ot-asset-register.html", "examples/water-plant.xlsx",
                          "examples/factory.xlsx", "tests/data/pcap2inventory-demo-assets.csv"],
                         cwd=ROOT, capture_output=True, text=True, timeout=120)
    assert out.returncode == 0, out.stderr
    return json.loads(out.stdout)


def test_no_script_errors(page):
    assert page["errors"] == []


@pytest.mark.parametrize("name", EXAMPLE_NAMES)
def test_page_checks_match_python(page, name):
    js = page["examples"][name]
    py = checks.evaluate(example(name))
    assert [a["codes"] for a in js["assets"]] == [r["codes"] for r in py["assets"]]
    assert js["conduits"] == [c["codes"] for c in py["conduits"]]
    assert js["zones"] == [[z["assets"], z["high"], z["with_issues"]] for z in py["zones"]]
    assert js["action"] == [py["assets"].index(r) for r in py["action"]]
    for k, v in py["totals"].items():
        if isinstance(v, float):
            assert abs(js["totals"][k] - v) < 1e-9, k
        else:
            assert js["totals"][k] == v, k
    assert js["svg"] > 7 and js["kpi"] == str(py["totals"]["assets"])


@pytest.mark.parametrize("name", EXAMPLE_NAMES)
def test_page_reads_the_workbook(page, name):
    imp = page["imported"][f"examples/{name}.xlsx"]
    py = checks.evaluate(example(name))
    assert len(imp["reg"]["assets"]) == len(example(name)["assets"])
    assert [a["codes"] for a in imp["result"]["assets"]] == [r["codes"] for r in py["assets"]]
    assert imp["result"]["conduits"] == [c["codes"] for c in py["conduits"]]


def test_page_reads_pcap2inventory(page):
    text = (ROOT / "tests" / "data" / "pcap2inventory-demo-assets.csv").read_text(encoding="utf-8")
    assert page["p2i"] == len(p2i.convert(text))
