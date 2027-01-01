"""Loads the kit's data files (data/*.yaml) and the example registers.

People using the kit never need this. It feeds tools/build_kit.py, the web page
and the tests, so that all of them use one source of truth.
"""

from __future__ import annotations

import datetime as dt
from functools import cache
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
EXAMPLES = ROOT / "examples"

EXAMPLE_NAMES = ("water-plant", "factory")

# Capacity of the workbook: data rows on each sheet
ASSET_ROWS = 1000
ZONE_ROWS = 100
CONDUIT_ROWS = 100

LEVEL_ORDER = [0, 1, 2, 3, 3.5, 4, 5]


def _load(path: Path):
    with path.open(encoding="utf-8") as f:
        return yaml.safe_load(f)


@cache
def register() -> dict:
    return _load(DATA / "register.yaml")


@cache
def roles() -> list[dict]:
    out = _load(DATA / "roles.yaml")["roles"]
    for r in out:
        r.setdefault("holds_program", False)
        r.setdefault("sis", False)
        r.setdefault("boundary", False)
        r.setdefault("p2i", [])
    return out


@cache
def catalogue() -> dict[str, dict[str, list[str]]]:
    return _load(DATA / "catalogue.yaml")["catalogue"]


@cache
def field_guide() -> dict:
    return _load(DATA / "field-guide.yaml")


@cache
def glossary() -> list[dict]:
    return _load(DATA / "glossary.yaml")["terms"]


@cache
def otcc_controls() -> dict[str, dict]:
    """All OTCC controls and subcontrols by ID: title (English summary), levels, Arabic summary."""
    cat = _load(DATA / "upstream" / "otcc.yaml")
    arabic = _load(DATA / "upstream" / "otcc-arabic.yaml")["controls"]
    out: dict[str, dict] = {}
    for d in cat["domains"]:
        for s in d["subdomains"]:
            for c in s["controls"]:
                for item in [c, *c.get("subcontrols", [])]:
                    out[item["id"]] = {
                        "id": item["id"],
                        "title": item["title"],
                        "levels": item["levels"],
                        "title_ar": arabic.get(item["id"], ""),
                        "subdomain": s["id"],
                    }
    return out


def level_names() -> dict:
    """Purdue level number -> the drop-down value, for example 1 -> 'L1 - Basic Control'."""
    return {float(x["level"]): x["value"] for x in register()["levels"]}


def level_label(level) -> str:
    """The drop-down value for a level number; '' when empty."""
    lv = to_level(level)
    return level_names().get(lv, "") if lv is not None else ""


def to_level(v):
    """A Purdue level as a number: from a number, or from a drop-down value like 'L3.5 - OT DMZ'."""
    if v is None or v == "" or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    for num, name in level_names().items():
        if s.casefold() == name.casefold():
            return num
    try:
        return float(s)
    except ValueError:
        return None


def to_date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return dt.date.fromisoformat(str(v)[:10])


def _fields(name, kind, items, keys):
    out = []
    for item in items:
        unknown = set(item) - set(keys)
        if unknown:
            raise ValueError(f"{name}: unknown {kind} fields {sorted(unknown)} in {item}")
        out.append({k: item.get(k) for k in keys})
    return out


@cache
def example(name: str) -> dict:
    """An example inventory: settings, assets, zones, conduits."""
    reg = _load(EXAMPLES / f"{name}.yaml")
    r = register()
    reg["assets"] = _fields(name, "asset", reg["assets"], [c["key"] for c in r["columns"] if c["kind"] != "auto"])
    reg["zones"] = _fields(name, "zone", reg["zones"], [c["key"] for c in r["zone_columns"]])
    reg["conduits"] = _fields(name, "conduit", reg["conduits"], [c["key"] for c in r["conduit_columns"]])
    return reg
