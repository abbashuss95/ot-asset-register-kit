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
CONDUIT_ROWS = 200
CHANGE_ROWS = 300

LEVEL_ORDER = [0, 1, 2, 3, 3.5, 4, 5]


def _load(path: Path):
    with path.open(encoding="utf-8") as f:
        return yaml.safe_load(f)


@cache
def register() -> dict:
    return _load(DATA / "register.yaml")


@cache
def asset_types() -> list[dict]:
    types = _load(DATA / "asset-types.yaml")["types"]
    for t in types:
        t.setdefault("backup", False)
        t.setdefault("sis", False)
        t.setdefault("boundary", False)
        t.setdefault("otcc", [])
        t.setdefault("p2i", [])
    return types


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


def level_label(level) -> str:
    if level is None or level == "":
        return ""
    return "3.5" if float(level) == 3.5 else str(int(level))


def to_level(v):
    """Excel stores a Purdue level as a number; anything else counts as empty."""
    if v is None or v == "" or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip())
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


@cache
def example(name: str) -> dict:
    """An example register: settings, assets, zones, conduits, changes."""
    reg = _load(EXAMPLES / f"{name}.yaml")
    keys = [c["key"] for c in register()["columns"]]
    assets = []
    for a in reg["assets"]:
        unknown = set(a) - set(keys)
        if unknown:
            raise ValueError(f"{name}: unknown asset fields {sorted(unknown)} in {a.get('id')}")
        assets.append({k: a.get(k) for k in keys})
    reg["assets"] = assets
    return reg
