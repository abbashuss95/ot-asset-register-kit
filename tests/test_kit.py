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
from kit_data import EXAMPLE_NAMES, ROOT, catalogue, example, field_guide, otcc_controls, register, roles

REG = register()


def test_otcc_ids_exist_and_have_arabic():
    ctl = otcc_controls()
    used = {x for c in REG["checks"] + REG["conduit_checks"] for x in c["otcc"]} | {x["id"] for x in REG["otcc_links"]}
    missing = sorted(u for u in used if u not in ctl)
    assert not missing, f"unknown OTCC IDs: {missing}"
    assert all(ctl[u]["title_ar"] for u in used)


def test_cisa_priorities():
    """CISA's Appendix A, Table 1: 14 high-priority attributes; the rest of the columns are marked as such."""
    high = [c["en"] for c in REG["columns"] if c["priority"] == "High"]
    assert len(high) == 14 and len(checks.HIGH_FIELDS) == 14
    assert {c["priority"] for c in REG["columns"]} <= {"High", "Medium", "Low", "Taxonomy", "Security", "Tracking",
                                                          "Auto"}
    by = {c["key"]: c["priority"] for c in REG["columns"]}
    assert by["owner"] == by["firmware"] == by["vlan"] == by["backup"] == "Medium"
    assert by["serial"] == by["notes"] == "Low"


def test_every_text_has_both_languages():
    for c in REG["columns"]:
        assert c["en"] and c["help_en"] and c["help_ar"], c["key"]
    for c in REG["checks"] + REG["conduit_checks"]:
        for k in ("en", "ar", "text_en", "text_ar"):
            assert c[k], (c["code"], k)
    for x in REG["levels"]:
        assert x["value"] and x["ar"]
    for link in REG["otcc_links"]:
        assert link["how_en"] and link["how_ar"]
    g = field_guide()
    assert len(g["en"]["tips"]) == len(g["ar"]["tips"])
    assert len(g["en"]["zones"]) == len(g["ar"]["zones"]) and len(g["en"]["conduits"]) == len(g["ar"]["conduits"])


def test_lists_and_roles_are_unique():
    ids = [r["id"] for r in roles()]
    assert len(ids) == len(set(ids))
    for name, items in REG["lists"].items():
        assert len(items) == len(set(items)), name
    mapped = [x for r in roles() for x in r["p2i"]]
    assert len(mapped) == len(set(mapped))


def test_catalogue_roles_exist():
    ids = {r["id"] for r in roles()}
    assert set(catalogue()) <= ids
    for role, makers in catalogue().items():
        assert makers, role


def test_pcap2inventory_roles_all_mapped():
    # role names used by pcap2inventory (pcap2inventory/roles.py, ROLE_LEVELS)
    names = {"Field device / remote I/O", "Controller (PLC / RTU / IED)", "Building automation controller",
             "HMI / SCADA server", "Engineering workstation", "Building automation workstation",
             "OPC UA / data server", "Historian / database server", "Infrastructure server (DNS / NTP / directory)",
             "IT host", "Unrecognised industrial client", "Router / gateway", "Network device",
             "External / internet host", "Unknown"}
    assert names <= set(p2i.ROLE_TO_TYPE)


@pytest.mark.parametrize("name", EXAMPLE_NAMES)
def test_examples_are_valid(name):
    reg = example(name)
    lists = REG["lists"]
    role_ids = {r["id"] for r in roles()}
    zones = {z["name"] for z in reg["zones"]}
    strict = {"criticality": set(lists["criticality"]), "status": set(lists["status"]),
              "source": set(lists["source"]), "logging": set(lists["logging"]) | {"N/A"},
              "backup": set(lists["backup"]) | {"N/A"}, "os": set(lists["os"])}
    for a in reg["assets"]:
        if a["role"]:
            assert a["role"] in role_ids, a["id"]
        for k, vals in strict.items():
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
    assert by["PLC-FLT-01"] == ["B2", "U1"]          # backup 2026-03-01 is older than 180 days
    assert by["MDM-W01"] == ["V1", "P1", "R1", "B1", "L1"]
    assert by["SIS-SCR-01"] == ["L1", "Z2"]
    assert by["PLC-OLD-01"] == []          # decommissioned: kept, not checked
    assert by["FW-OT-01"] == []            # firewall: no level/zone check
    f = checks.evaluate(example("factory"))
    assert [r["asset"]["id"] for r in f["action"]][:3] == ["PLC-L2-01", "ROB-L2-01", "SAF-L2-01"]


def test_check_rules_edge_cases():
    base = {"settings": {"asof": "2026-06-30", "review_days": 30},
            "zones": [{"name": "A", "level_from": 1, "level_to": 1, "sis": "No"},
                      {"name": "S", "level_from": 0, "level_to": 1, "sis": "yes"},
                      {"name": "I", "level_from": 5, "level_to": 5}],
            "conduits": [{"id": "c1", "zone_a": "a", "zone_b": "I", "path": "Firewall", "purpose": "x"},
                         {"id": "c2", "zone_a": "S", "zone_b": "A", "purpose": "x"}]}
    a = {"id": "X", "hostname": "x", "role": "safety controller (sis)", "level": "L1 - Basic Control", "zone": "s",
         "owner": "o", "criticality": "High", "verified": "2026-06-01", "backup": "project / config file", "backup_date": "2026-06-01",
         "logging": "Syslog to SIEM", "os": "N/A"}
    r = checks.evaluate({**base, "assets": [a]})
    assert r["assets"][0]["codes"] == []                       # case-insensitive like Excel
    r = checks.evaluate({**base, "assets": [{**a, "verified": "2026-05-30", "backup": "unknown", "logging": "none",
                                             "os": "Windows 7 (eol)"}]})
    assert r["assets"][0]["codes"] == ["V1", "S1", "B1", "L1"]  # 31 days old
    r = checks.evaluate({**base, "assets": [{**a, "passwords": "no", "remote": "direct vendor access", "vulns": "2",
                                             "backup_date": "2025-12-31"}]})
    assert r["assets"][0]["codes"] == ["P1", "R1", "B2", "U1"]  # backup 181 days old (180 by default)
    r = checks.evaluate({**base, "assets": [{**a, "backup_date": "2026-01-01", "vulns": "n/a", "backup": "N/A"}]})
    assert r["assets"][0]["codes"] == []                       # 'N/A' is no backup to age; text is not a count
    r = checks.evaluate({**base, "assets": [{**a, "zone": "A"}]})
    assert r["assets"][0]["codes"] == ["Z2"]
    assert [c["codes"] for c in r["conduits"]] == [["K4"], []]   # firewall path: K1 not raised
    assert r["assets"][0]["completeness"] == pytest.approx(6 / 14)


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


@pytest.mark.parametrize("name", EXAMPLE_NAMES)
def test_workbook_matches_python(built, name):
    wb = openpyxl.load_workbook(built[f"examples/{name}.xlsx"], data_only=True)
    res = checks.evaluate(example(name))
    ws = wb["Asset Inventory"]
    ci = {k: openpyxl.utils.column_index_from_string(v) for k, v in build_kit.L.items()}
    for i, r in enumerate(res["assets"]):
        row = build_kit.FIRST + i
        assert ws.cell(row, ci["id"]).value == (r["asset"]["id"] or None)
        assert ws.cell(row, ci["issues_n"]).value == (r["issues"] if r["active"] else None)
        for c in checks.ASSET_CHECKS:
            col = openpyxl.utils.column_index_from_string(build_kit.FCOL[c])
            assert ws.cell(row, col).value == int(r["flags"][c]), (r["asset"]["id"], c)
    assert ws.cell(build_kit.FIRST + len(res["assets"]), ci["active"]).value == 0
    s = wb["Summary"]
    labels = {s.cell(r, 1).value: s.cell(r, 2).value for r in range(1, s.max_row + 1)}
    assert labels["In scope (not Decommissioned)"] == res["totals"]["assets"]
    assert labels["Assets with at least one issue"] == res["totals"]["with_issues"]
    act = wb["Action list"]
    ids = [act.cell(5 + i, 2).value for i in range(len(res["action"]))]
    assert ids == [x["asset"]["id"] for x in res["action"]]
    assert act.cell(5 + len(res["action"]), 2).value in (None, "")


@pytest.mark.parametrize("lang", ["en", "ar"])
def test_template_layout(built, lang):
    wb = openpyxl.load_workbook(built[build_kit.TEMPLATES[lang]])
    assert wb.sheetnames == ["Asset Inventory", "Zones", "Conduits", "Summary", "Action list", "Field Guide",
                             "Lists", "Cat_RM", "Cat_MM"]
    ai = wb["Asset Inventory"]
    assert [c.value for c in ai[4]][:len(REG["columns"]) + 2] == [c["en"] for c in REG["columns"]] + ["Issues",
                                                                                                  "Check results"]
    assert ai["A5"].value == "PLC-U1-001" and ai["A6"].value is None     # one example row
    for n in ("Lists", "Cat_RM", "Cat_MM"):
        assert wb[n].sheet_state == "hidden", n
    assert wb["Summary"].protection.sheet and wb["Action list"].protection.sheet
    assert not ai.protection.sheet
    dv = {str(d.sqref).split(":")[0]: d.formula1 for d in ai.data_validations.dataValidation}
    assert "Zones" in dv["L5"] and "Cat_RM" in dv["D5"] and "Cat_MM" in dv["E5"]
    guide = [wb["Field Guide"].cell(r, 3).value for r in range(2, 28)]
    arabic = any(re.search("[\u0600-\u06ff]", str(x or "")) for x in guide)
    assert arabic == (lang == "ar")
    if lang == "en":   # the English copy has no Arabic anywhere
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    assert not re.search("[\u0600-\u06ff]", str(c.value or "")), (ws.title, c.coordinate)


def test_csv_round_trip(built):
    text = built["examples/water-plant-assets.csv"].read_text(encoding="utf-8")
    assert text.startswith("\ufeff")
    rows = list(csv.DictReader(io.StringIO(text.lstrip("\ufeff"))))
    assert len(rows) == len(example("water-plant")["assets"])
    assert rows[0]["Asset ID"] == "PLC-INT-01" and rows[0]["Purdue Level"] == "L1 - Basic Control"


def test_p2i_conversion():
    text = (ROOT / "tests" / "data" / "pcap2inventory-demo-assets.csv").read_text(encoding="utf-8")
    rows = p2i.convert(text)
    assert len(rows) == 19
    plc = next(r for r in rows if r["hostname"] == "plc-intake")
    assert plc["role"] == "PLC" and plc["level"] == 1 and plc["zone"] == "Basic control"
    assert plc["verified"] == dt.date(2026, 1, 15)


def test_readme_numbers_match_examples():
    """Numbers quoted in the README must be what the examples really produce."""
    for readme in ("README.md", "README.ar.md"):
        text = (ROOT / readme).read_text(encoding="utf-8")
        for name in EXAMPLE_NAMES:
            t = checks.evaluate(example(name))["totals"]
            m = re.search(rf"<!-- {name}: (\d+) assets, (\d+) with issues, (\d+) high with issues -->", text)
            assert m, f"{readme}: marker for {name} missing"
            assert tuple(int(x) for x in m.groups()) == (t["assets"], t["with_issues"], t["high_with_issues"])


def test_readme_counts_match_data():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    assert f"**{len(REG['columns'])} columns**" in readme
    assert f"**{len(REG['checks']) + len(REG['conduit_checks'])} checks**" in readme
    for c in REG["checks"] + REG["conduit_checks"]:
        assert f"| {c['code']} |" in readme
