"""The inventory checks, in Python.

The same rules are written as Excel formulas (build_kit.py) and in JavaScript
(web/app.js). The tests run all three on the examples and compare the results,
so this file is the reference for what each check means.

Text comparisons ignore case, like Excel's MATCH, COUNTIF and SEARCH.
"""

from __future__ import annotations

import datetime as dt
import math
from collections import Counter

from kit_data import LEVEL_ORDER, register, roles, to_date, to_level

ASSET_CHECKS = [c["code"] for c in register()["checks"]]
CONDUIT_CHECKS = [c["code"] for c in register()["conduit_checks"]]
CRIT_RANK = {"high": 1, "medium": 2, "low": 3}
# the 14 fields CISA marks as high priority, counted by Completeness %
HIGH_FIELDS = [c["key"] for c in register()["columns"] if c["priority"] == "High"]


def _s(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v)


def _k(v) -> str:
    """Comparison key: what Excel would consider equal text."""
    return _s(v).strip().casefold() if _s(v).strip() else ""


def _blank(v) -> bool:
    return _s(v) == ""


def level_index(level):
    lv = to_level(level)
    if lv is None:
        return None
    try:
        return LEVEL_ORDER.index(lv)
    except ValueError:
        return None


def settings_of(reg: dict) -> dict:
    s = dict(reg.get("settings") or {})
    return {
        "asof": to_date(s.get("asof")) or dt.date.today(),
        "asof_set": to_date(s.get("asof")) is not None,
        "review_days": int(s.get("review_days") or register()["review_days"]),
        "backup_days": int(s.get("backup_days") or register()["backup_days"]),
        "organization": s.get("organization") or "",
        "site": s.get("site") or "",
        "guide": "ar" if str(s.get("guide", "")).strip() == "ar" else "en",
    }


def number(v) -> float:
    """A cell as a number, like Excel's IFERROR(--x,0): blank or text that is not a number counts as 0."""
    try:
        return float(_s(v).strip())
    except ValueError:
        return 0.0


def completeness(a: dict):
    """Share of the 14 high-priority fields that are filled and not 'Unknown'; None for a row without an ID."""
    if _blank(a.get("id")):
        return None
    return sum(1 for k in HIGH_FIELDS if not _blank(a.get(k)) and _k(a.get(k)) != "unknown") / len(HIGH_FIELDS)


def evaluate(reg: dict) -> dict:
    """Run every check. Returns per-asset, per-zone and per-conduit results plus totals."""
    st = settings_of(reg)
    asof = st["asof"]
    role_by = {_k(r["id"]): r for r in roles()}
    zones = reg.get("zones") or []
    zone_by = {}
    for z in zones:
        if not _blank(z.get("name")) and _k(z["name"]) not in zone_by:
            zone_by[_k(z["name"])] = z
    assets = reg.get("assets") or []
    id_count = Counter(_k(a.get("id")) for a in assets if not _blank(a.get("id")))
    ip_count = Counter(_k(a.get("ip")) for a in assets if not _blank(a.get("ip")))

    rows = []
    for a in assets:
        has_any = not (_blank(a.get("id")) and _blank(a.get("hostname")) and _blank(a.get("role")))
        active = has_any and _k(a.get("status")) != "decommissioned"
        role = role_by.get(_k(a.get("role")), {})
        z = zone_by.get(_k(a.get("zone")))
        zfrom = to_level(z.get("level_from")) if z else None
        zto = to_level(z.get("level_to")) if z else None
        zsis = _k(z.get("sis")) == "yes" if z else False
        lvl = to_level(a.get("level"))
        verified = to_date(a.get("verified"))
        backup_date = to_date(a.get("backup_date"))
        f = {c: False for c in ASSET_CHECKS}
        if active:
            f["D1"] = any(_blank(a.get(k)) for k in ("id", "hostname", "role", "level", "zone"))
            f["D2"] = not _blank(a.get("id")) and id_count[_k(a["id"])] > 1
            f["D3"] = not _blank(a.get("ip")) and ip_count[_k(a["ip"])] > 1
            f["O1"] = _blank(a.get("owner"))
            f["C1"] = _blank(a.get("criticality"))
            f["V1"] = verified is None or verified < asof - dt.timedelta(days=st["review_days"])
            f["S1"] = "eol" in _k(a.get("os"))
            f["P1"] = _k(a.get("passwords")) == "no"
            f["R1"] = _k(a.get("remote")) == "direct vendor access"
            f["B1"] = bool(role.get("holds_program")) and _k(a.get("backup")) in ("", "none", "unknown")
            f["B2"] = _k(a.get("backup")) not in ("", "none", "unknown", "n/a") and (
                backup_date is None or backup_date < asof - dt.timedelta(days=st["backup_days"]))
            f["L1"] = _k(a.get("logging")) == "none"
            f["U1"] = number(a.get("vulns")) > 0
            f["Z1"] = (lvl is not None and z is not None and not role.get("boundary")
                       and zfrom is not None and zto is not None and (lvl < zfrom or lvl > zto))
            f["Z2"] = bool(role.get("sis")) and z is not None and not zsis
            f["Z3"] = not _blank(a.get("zone")) and z is None
        codes = [c for c in ASSET_CHECKS if f[c]]
        rows.append({
            "asset": a,
            "active": active,
            "flags": f,
            "codes": codes,
            "issues": len(codes),
            "completeness": completeness(a),
            "zone_found": z is not None,
            "crit_rank": CRIT_RANK.get(_k(a.get("criticality")), 4),
        })

    zrows = []
    for z in zones:
        mine = [r for r in rows if r["active"] and not _blank(z.get("name"))
                and _k(r["asset"].get("zone")) == _k(z["name"])]
        zrows.append({
            "zone": z,
            "assets": len(mine),
            "high": sum(1 for r in mine if _k(r["asset"].get("criticality")) == "high"),
            "with_issues": sum(1 for r in mine if r["issues"] > 0),
        })

    crows = []
    for c in reg.get("conduits") or []:
        za, zb = zone_by.get(_k(c.get("zone_a"))), zone_by.get(_k(c.get("zone_b")))
        f = {k: False for k in CONDUIT_CHECKS}
        has_any = not (_blank(c.get("id")) and _blank(c.get("zone_a")) and _blank(c.get("zone_b")))
        ia1 = ia2 = ib1 = ib2 = None
        if za:
            ia1, ia2 = level_index(za.get("level_from")), level_index(za.get("level_to"))
        if zb:
            ib1, ib2 = level_index(zb.get("level_from")), level_index(zb.get("level_to"))
        if has_any:
            if None not in (ia1, ia2, ib1, ib2):
                gap = max(ib1 - ia2, ia1 - ib2)
                f["K1"] = gap > 1 and _k(c.get("path")) in ("", "none", "unknown")
            f["K2"] = _k(c.get("remote")) == "direct vendor access"
            f["K3"] = _blank(c.get("purpose"))
            fa = to_level(za.get("level_from")) if za else None
            fb = to_level(zb.get("level_from")) if zb else None
            if fa is not None and fb is not None:
                f["K4"] = (fa == 5 and fb <= 3) or (fb == 5 and fa <= 3)
        codes = [k for k in CONDUIT_CHECKS if f[k]]
        crows.append({"conduit": c, "flags": f, "codes": codes, "issues": len(codes), "active": has_any})

    active = [r for r in rows if r["active"]]
    n = len(active)

    def pct(x):
        return x / n if n else 0.0

    count = {c: sum(1 for r in rows if r["flags"][c]) for c in ASSET_CHECKS}
    count.update({k: sum(1 for r in crows if r["flags"][k]) for k in CONDUIT_CHECKS})
    auto = {_k(s) for s in register()["automatic_sources"]}
    comp = [r["completeness"] for r in rows if r["completeness"] is not None]
    totals = {
        "assets": n,
        "decommissioned": sum(1 for a in assets if _k(a.get("status")) == "decommissioned"),
        "with_issues": sum(1 for r in active if r["issues"] > 0),
        "high": sum(1 for r in active if _k(r["asset"].get("criticality")) == "high"),
        "high_with_issues": sum(1 for r in active if r["issues"] > 0
                                and _k(r["asset"].get("criticality")) == "high"),
        "completeness_avg": math.fsum(comp) / len(comp) if comp else 0.0,
        "verified_pct": pct(n - count["V1"]),
        "owner_pct": pct(n - count["O1"]),
        "criticality_pct": pct(n - count["C1"]),
        "automatic_pct": pct(sum(1 for r in active if _k(r["asset"].get("source")) in auto)),
        "zones": sum(1 for z in zones if not _blank(z.get("name"))),
        "conduits": sum(1 for c in crows if c["active"]),
        "conduits_with_issues": sum(1 for c in crows if c["issues"] > 0),
        "count": count,
    }
    action = sorted((r for r in active if r["issues"] > 0),
                    key=lambda r: (r["crit_rank"], rows.index(r)))
    return {"settings": st, "assets": rows, "zones": zrows, "conduits": crows, "totals": totals, "action": action}


def measure(res: dict, name: str):
    """Indicator values for the OTCC evidence (see otcc_links in data/register.yaml)."""
    if not name:
        return None
    t = res["totals"]
    if name.endswith("_pct"):
        return t[name]
    if name.startswith("count_"):
        return sum(t["count"][c] for c in name[len("count_"):].split("_"))
    raise KeyError(name)
