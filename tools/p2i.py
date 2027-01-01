"""Turns pcap2inventory's assets.csv into inventory rows.

The web page does the same mapping; the tests compare it with this file.
pcap2inventory: https://github.com/abbashuss95/pcap2inventory
"""

from __future__ import annotations

import csv
import datetime as dt
import io
import re

from kit_data import roles

ROLE_TO_TYPE = {role: r["id"] for r in roles() for role in r["p2i"]}


def ports_of(served: str) -> str:
    """'SMB (tcp/445), DNS (udp/53)' -> '445/tcp, 53/udp'."""
    return ", ".join(dict.fromkeys(f"{n}/{p}" for p, n in re.findall(r"\((tcp|udp)/(\d+)\)", served)))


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
        "hostname": (row.get("name") or "").strip() or (row.get("ip") or "").strip(),
        "role": ROLE_TO_TYPE.get(role, "Other"),
        "manufacturer": (row.get("mac_vendor") or "").strip(),
        "ip": (row.get("ip") or "").strip(),
        "mac": (row.get("mac") or "").strip(),
        "protocols": (row.get("protocols_served") or "").strip() or (row.get("protocols_used") or "").strip(),
        "level": float(level) if level.replace(".", "", 1).isdigit() else None,
        "zone": zone.split(" ", 1)[1] if " " in zone else zone,
        "vlan": (row.get("vlans") or "").strip(),
        "ports": ports_of(row.get("protocols_served") or ""),
        "source": "pcap2inventory",
        "verified": verified,
        "notes": f"pcap2inventory: {role} ({(row.get('confidence') or '').strip()} confidence). "
                 f"{(row.get('role_meaning') or '').strip()}",
    }
    return out


def convert(text: str) -> list[dict]:
    text = text.lstrip("\ufeff")
    return [convert_row(r) for r in csv.DictReader(io.StringIO(text)) if (r.get("id") or "").strip()]
