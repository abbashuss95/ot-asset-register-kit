"""Data, workbook and CSV tests. Run with: pytest -q"""

from __future__ import annotations

import csv
import datetime as dt
import io
import re
import subprocess
import sys

import openpyxl
import pytest

import build_kit
import checks
import p2i
from kit_data import EXAMPLE_NAMES, ROOT, asset_types, example, otcc_controls, register

REG = register()


def test_otcc_ids_exist_and_have_arabic():
    ctl = otcc_controls()
    used = {x for c in REG["checks"] + REG["conduit_checks"] for x in c["otcc"]}
    used |= {x["id"] for x in REG["otcc_links"]} | {x for t in asset_types() for x in t["otcc"]}
    missing = sorted(u for u in used if u not in ctl)
    assert not missing, f"unknown OTCC IDs: {missing}"
    assert all(ctl[u]["title_ar"] for u in used)


def test_every_text_has_both_languages():
    for c in REG["columns"]:
        assert c["en"] and c["ar"] and c["help_en"] and c["help_ar"], c["key"]
    for c in REG["checks"] + REG["conduit_checks"]:
        for k in ("en", "ar", "rule_en", "rule_ar", "fix_en", "fix_ar"):
            assert c[k], (c["code"], k)
    for t in asset_types():
        for k in ("en", "ar", "desc_en", "desc_ar"):
            assert t[k], (t["id"], k)
    for link in REG["otcc_links"]:
        assert link["how_en"] and link["how_ar"]


def test_lists_and_types_are_unique():
    ids = [t["id"] for t in asset_types()]
    assert len(ids) == len(set(ids))
    for name, items in REG["lists"].items():
        vals = [i["value"] for i in items]
        assert len(vals) == len(set(vals)), name
    roles = [r for t in asset_types() for r in t["p2i"]]
    assert len(roles) == len(set(roles))


def test_pcap2inventory_roles_all_mapped():
    # role names used by pcap2inventory (pcap2inventory/roles.py, ROLE_LEVELS)
    roles = {"Field device / remote I/O", "Controller (PLC / RTU / IED)", "Building automation controller",
             "HMI / SCADA server", "Engineering workstation", "Building automation workstation",
             "OPC UA / data server", "Historian / database server", "Infrastructure server (DNS / NTP / directory)",
             "IT host", "Unrecognised industrial client", "Router / gateway", "Network device",
             "External / internet host", "Unknown"}
    assert roles <= set(p2i.ROLE_TO_TYPE)


@pytest.mark.parametrize("name", EXAMPLE_NAMES)
def test_examples_are_valid(name):
    reg = example(name)
    lists = REG["lists"]
    types = {t["id"] for t in asset_types()}
    zones = {z["id"] for z in reg["zones"]}
    allowed = {c["key"]: {i["value"] for i in lists[c["list"]]} for c in REG["columns"]
               if c.get("list") and c["list"] in lists}
    for a in reg["assets"]:
        if a["type"]:
            assert a["type"] in types, a["id"]
        for k, vals in allowed.items():
            if a.get(k) not in (None, ""):
                assert a[k] in vals, (a["id"], k, a[k])
        if a.get("level") is not None:
            assert a["level"] in (0, 1, 2, 3, 3.5, 4, 5)
    for c in reg["conduits"]:
        assert c["zone_a"] in zones and c["zone_b"] in zones, c["id"]


def test_every_check_fires_in_some_example():
    """The examples are teaching material: each check should appear at least once."""
    seen = set()
    for n in EXAMPLE_NAMES:
        t = checks.evaluate(example(n))["totals"]["count"]
        seen |= {c for c, v in t.items() if v}
    assert seen == set(checks.ASSET_CHECKS + checks.CONDUIT_CHECKS)


def test_expected_example_results():
    w = checks.evaluate(example("water-plant"))
    assert w["totals"]["assets"] == 34 and w["totals"]["decommissioned"] == 1
    by = {r["asset"]["id"]: r["codes"] for r in w["assets"]}
    assert by["HMI-02"] == ["D3", "S1", "L1", "U1"]
    assert by["SIS-SCR-01"] == ["L1", "Z2"]
    assert by["PLC-OLD-01"] == []          # decommissioned: kept, not checked
    assert by["FW-OT-01"] == []            # firewall: no level/zone check
    f = checks.evaluate(example("factory"))
    assert [r["asset"]["id"] for r in f["action"]][:3] == ["PLC-L2-01", "ROB-L2-01", "GW-L2-01"]


def test_check_rules_edge_cases():
    base = {"settings": {"asof": "2026-06-30", "review_days": 30, "backup_days": 10},
            "zones": [{"id": "A", "level_from": 1, "level_to": 1, "sis": "No"},
                      {"id": "S", "level_from": 0, "level_to": 1, "sis": "yes"},
                      {"id": "I", "level_from": 5, "level_to": 5}],
            "conduits": [{"id": "c1", "zone_a": "a", "zone_b": "I", "path": "Firewall", "purpose": "x"},
                         {"id": "c2", "zone_a": "S", "zone_b": "A", "purpose": "x"}]}
    a = {"id": "X", "name": "x", "type": "sis controller", "level": 1, "zone": "s", "owner": "o",
         "criticality": "High", "verified": "2026-06-01", "backup": "offline copy", "backup_date": "2026-06-25"}
    r = checks.evaluate({**base, "assets": [a]})
    assert r["assets"][0]["codes"] == []                       # case-insensitive like Excel
    r = checks.evaluate({**base, "assets": [{**a, "verified": "2026-05-30", "backup_date": "2026-06-19"}]})
    assert r["assets"][0]["codes"] == ["V1", "B2"]             # 31 and 11 days old
    r = checks.evaluate({**base, "assets": [{**a, "zone": "A", "vulns": "3"}]})
    assert r["assets"][0]["codes"] == ["Z2"]                   # text vulns count as 0, like N()
    assert [c["codes"] for c in r["conduits"]] == [["K4"], []]   # firewall path: K1 not raised


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    return build_kit.outputs(tmp_path_factory.mktemp("build"))


def test_build_is_reproducible(built, tmp_path):
    again = build_kit.outputs(tmp_path / "again")
    for rel, p in built.items():
        assert build_kit._digest(p) == build_kit._digest(again[rel]), rel


def test_committed_files_up_to_date():
    out = subprocess.run([sys.executable, str(ROOT / "tools" / "build_kit.py"), "--check"], capture_output=True,
                         text=True)
    assert out.returncode == 0, out.stdout


def _cell_values(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    return wb


@pytest.mark.parametrize("name", EXAMPLE_NAMES)
def test_workbook_matches_python(built, name):
    wb = openpyxl.load_workbook(built[f"examples/{name}.xlsx"], data_only=True)
    res = checks.evaluate(example(name))
    ws = wb["Assets"]
    ci = {k: openpyxl.utils.column_index_from_string(v) for k, v in build_kit.L.items()}
    for i, r in enumerate(res["assets"]):
        row = build_kit.FIRST + i
        assert ws.cell(row, ci["id"]).value == (r["asset"]["id"] or None)
        assert ws.cell(row, ci["issues_n"]).value == r["issues"]
        for c in checks.ASSET_CHECKS:
            assert ws.cell(row, ci["f_" + c]).value == int(r["flags"][c]), (r["asset"]["id"], c)
    assert ws.cell(build_kit.FIRST + len(res["assets"]), ci["active"]).value == 0
    d = wb["Dashboard"]
    assert d["B6"].value == res["totals"]["assets"]
    act = wb["Action list"]
    ids = [act.cell(5 + i, 2).value for i in range(len(res["action"]))]
    assert ids == [x["asset"]["id"] for x in res["action"]]
    assert act.cell(5 + len(res["action"]), 2).value in (None, "")


def test_template_is_empty_and_has_all_sheets(built):
    wb = openpyxl.load_workbook(built["kit/ot-asset-register.xlsx"])
    assert wb.sheetnames[:5] == ["Start", "Assets", "Zones", "Conduits", "Dashboard"]
    assert wb["Assets"]["A5"].value is None
    assert wb["Lists"].sheet_state == "hidden"
    dv = [d for d in wb["Assets"].data_validations.dataValidation if "C5" in str(d.sqref)]
    assert dv and "Asset types" in dv[0].formula1


def test_csv_round_trip(built):
    text = built["examples/water-plant-assets.csv"].read_text(encoding="utf-8")
    assert text.startswith("\ufeff")
    rows = list(csv.DictReader(io.StringIO(text.lstrip("\ufeff"))))
    assert len(rows) == len(example("water-plant")["assets"])
    assert rows[0]["Asset ID"] == "PLC-INT-01" and rows[0]["Purdue level"] == "1"


def test_p2i_conversion():
    text = (ROOT / "tests" / "data" / "pcap2inventory-demo-assets.csv").read_text(encoding="utf-8")
    rows = p2i.convert(text)
    assert len(rows) == 19
    plc = next(r for r in rows if r["name"] == "plc-intake")
    assert plc["type"] == "PLC" and plc["level"] == 1 and plc["zone"] == "Z1"
    assert plc["verified"] == dt.date(2026, 1, 15)


def test_readme_numbers_match_examples():
    """Numbers quoted in the README must be what the examples really produce."""
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for name in EXAMPLE_NAMES:
        t = checks.evaluate(example(name))["totals"]
        m = re.search(rf"<!-- {name}: (\d+) assets, (\d+) with issues, (\d+) high with issues -->", readme)
        assert m, f"README marker for {name} missing"
        assert tuple(int(x) for x in m.groups()) == (t["assets"], t["with_issues"], t["high_with_issues"])


def test_readme_counts_match_data():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    from kit_data import glossary
    assert f"type ({len(asset_types())} OT asset types)" in readme
    assert f"{len(glossary())} terms" in readme
    assert f"{len(REG['otcc_links'])} OTCC controls the register supports" in readme
    assert f"**{len(REG['columns'])} columns**" in readme
    assert f"**{len(REG['checks']) + len(REG['conduit_checks'])} checks**" in readme
    for c in REG["checks"] + REG["conduit_checks"]:
        assert f"| {c['code']} |" in readme
