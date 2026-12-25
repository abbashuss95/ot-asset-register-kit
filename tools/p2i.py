"""Turns pcap2inventory's assets.csv into register rows.

The workbook's "Import pcap2inventory" sheet and the web page do the same
mapping; the tests compare them with this file.
pcap2inventory: https://github.com/abbashuss95/pcap2inventory
"""

from __future__ import annotations

import csv
import datetime as dt
import io

from kit_data import asset_types

ROLE_TO_TYPE = {role: t["id"] for t in asset_types() for role in t["p2i"]}


def convert_row(row: dict) -> dict:
    role = (row.get("suggested_role") or "").strip()
    zone = (row.get("suggested_zone") or "").strip()
    level = (row.get("level") or "").strip()
    last = (row.get("last_seen") or "").strip()
    verified = None
    if last:
        try:
            verified = dt.date.fromisoformat(last[:10])
        except ValueError:
            verified = None
    ident = (row.get("id") or "").strip()
    out = {
        "id": ident,
        "name": (row.get("name") or "").strip() or (row.get("ip") or "").strip(),
        "type": ROLE_TO_TYPE.get(role, "Other"),
        "vendor": (row.get("mac_vendor") or "").strip(),
        "ip": (row.get("ip") or "").strip(),
        "mac": (row.get("mac") or "").strip(),
        "protocols": (row.get("protocols_served") or "").strip() or (row.get("protocols_used") or "").strip(),
        "level": float(level) if level.replace(".", "", 1).isdigit() else None,
        "zone": zone.split(" ")[0] if zone else "",
        "source": "pcap2inventory",
        "verified": verified,
        "notes": f"pcap2inventory: {role} ({(row.get('confidence') or '').strip()} confidence). "
                 f"{(row.get('role_meaning') or '').strip()}",
    }
    return out


def convert(text: str) -> list[dict]:
    text = text.lstrip("\ufeff")
    return [convert_row(r) for r in csv.DictReader(io.StringIO(text)) if (r.get("id") or "").strip()]
