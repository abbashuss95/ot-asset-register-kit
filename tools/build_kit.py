"""Builds the kit from data/*.yaml and examples/*.yaml.

    python tools/build_kit.py          # write kit/, examples/*.xlsx, examples/*.csv, kit/*.html
    python tools/build_kit.py --check  # fail if the committed files are out of date

People using the kit never need this. Every formula cell also gets its value
calculated in Python (tools/checks.py), so the file shows correct results even
in viewers that do not recalculate; Excel, LibreOffice and Google Sheets
recalculate on open anyway. The tests compare both.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import hashlib
import io
import json
import math
import sys
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

sys.path.insert(0, str(Path(__file__).resolve().parent))

import checks  # noqa: E402
import p2i  # noqa: E402
from kit_data import (  # noqa: E402
    ASSET_ROWS,
    CONDUIT_ROWS,
    EXAMPLE_NAMES,
    ROOT,
    ZONE_ROWS,
    catalogue,
    example,
    field_guide,
    glossary,
    level_label,
    otcc_controls,
    register,
    roles,
    to_date,
)

VERSION = "0.3.0"
FONT = "Calibri"
NAVY = "1F3864"
PRIORITY_COLOUR = {"High": "C00000", "Medium": "BF8F00", "Taxonomy": NAVY, "Security": "7030A0", "Low": "548235",
                   "Tracking": "548235", "Auto": "595959"}
EPOCH = dt.date(1899, 12, 30)
TEMPLATE_ASOF = dt.date(2026, 12, 20)   # stored results of the template are worked out for this date
TEMPLATES = {"en": "kit/OT_Asset_Inventory_EN.xlsx", "ar": "kit/OT_Asset_Inventory_AR.xlsx"}

# ---------------------------------------------------------------- layout
REG = register()
COLS = REG["columns"]
KEYS = [c["key"] for c in COLS]
NC = len(KEYS)
L = {k: xl_col_to_name(i) for i, k in enumerate(KEYS)}              # A..AD: the columns people fill in
L.update({"issues_n": xl_col_to_name(NC), "issues": xl_col_to_name(NC + 1)})   # AE, AF
HELP = ["active", "level_n", "zfound", "zfrom", "zto", "zsis", "holds"]   # hidden helpers, AG..AM
for i, k in enumerate(HELP):
    L[k] = xl_col_to_name(NC + 2 + i)
FLAGS = [c["code"] for c in REG["checks"]]
FCOL = {code: xl_col_to_name(NC + 2 + len(HELP) + i) for i, code in enumerate(FLAGS)}   # one hidden column per check
KEYCOL = xl_col_to_name(NC + 2 + len(HELP) + len(FLAGS))              # sort key for the Action list
LASTCOL = L["notes"]                                                  # last column people fill in
ISS, RES = L["issues_n"], L["issues"]
FIRST, LAST = 5, 4 + ASSET_ROWS
ZF, ZL = 5, 4 + ZONE_ROWS
CF, CL = 5, 4 + CONDUIT_ROWS
CCOL = dict(zip((c["code"] for c in REG["conduit_checks"]), "STUV", strict=True))
LISTS = REG["lists"]
LEVELS = REG["levels"]
ROLES = roles()
AI = "'Asset Inventory'!"
PNAME, PNUM, PIDX = "Lists!$B$2:$B$38", "Lists!$L$2:$L$38", "Lists!$M$2:$M$38"
ZNAMES = f"Zones!$A${ZF}:$A${ZL}"
CHECK_NAME_ROW = {c["code"]: 2 + i for i, c in enumerate(REG["checks"] + REG["conduit_checks"])}


def _set_row(ws, row: int, height: float) -> None:
    """Set a row height rounded to whole pixels (0.75 pt), so every XlsxWriter build writes the same file."""
    ws.set_row(row, round(height / 0.75) * 0.75)


def xl_date(d):
    d = to_date(d)
    return (d - EPOCH).days if d else ""


def _s(v) -> str:
    return checks._s(v)


def rng(col, a=FIRST, b=LAST, sheet=AI):
    return f"{sheet}${col}${a}:${col}${b}"


class F:
    """Cached cell formats."""

    def __init__(self, wb):
        self.wb, self.cache = wb, {}

    def __call__(self, **kw):
        kw.setdefault("font_name", FONT)
        kw.setdefault("font_size", 10)
        key = tuple(sorted(kw.items()))
        if key not in self.cache:
            self.cache[key] = self.wb.add_format(kw)
        return self.cache[key]


def build_workbook(path: Path, reg: dict | None, lang: str, title_suffix: str = "", shot: dict | None = None) -> dict:
    """Write one workbook. reg=None writes the empty template, with its example rows.

    shot={"sheet": name, "area": "A1:K12", "hide": ["G", ...]} prints only that area of that sheet
    (tools/make_images.py uses it for the pictures in docs/images)."""
    template = reg is None
    if template:
        reg = {"settings": {"asof": TEMPLATE_ASOF}, "assets": [_example_asset()], "zones": _example_zones(),
               "conduits": _example_conduits()}
    res = checks.evaluate(reg)
    st = res["settings"]
    wb = xlsxwriter.Workbook(str(path), {"strings_to_numbers": False, "strings_to_formulas": False,
                                         "strings_to_urls": False})
    wb.set_properties({"title": "OT Asset Inventory", "subject": "OT asset inventory (CISA fields, IEC 62443 zones, OTCC checks)",
                       "author": "ot-asset-register-kit", "company": "", "comments": f"ot-asset-register-kit {VERSION}",
                       "created": dt.datetime(2026, 12, 25)})
    f = F(wb)
    thin = {"border": 1, "border_color": "BFBFBF", "valign": "vcenter"}
    fmt = {
        "title": f(bold=True, font_size=16, font_color=NAVY),
        "note": f(italic=True, font_size=9, font_color="595959"),
        "cell": f(**thin),
        "cell_d": f(**thin, num_format="yyyy-mm-dd"),
        "cell_p": f(**thin, num_format="0%"),
        "cell_w": f(**thin, text_wrap=True),
        "cell_n": f(**thin, num_format="0"),
        "ex_n": f(**thin, italic=True, font_color="808080", num_format="0"),
        "ex": f(**thin, italic=True, font_color="808080"),
        "ex_d": f(**thin, italic=True, font_color="808080", num_format="yyyy-mm-dd"),
        "ex_p": f(**thin, italic=True, font_color="808080", num_format="0%"),
        "hidden": f(font_color="808080"),
        "sum_head": f(bold=True, font_color="FFFFFF", bg_color=NAVY),
        "sum_lab": f(),
        "sum_num": f(num_format="0"),
        "sum_pct": f(num_format="0%"),
        "sum_in": f(locked=False, bg_color="FFF2CC", border=1, border_color="BFBFBF"),
        "sum_in_d": f(locked=False, bg_color="FFF2CC", border=1, border_color="BFBFBF", num_format="yyyy-mm-dd",
                      align="left"),
        "sum_in_n": f(locked=False, bg_color="FFF2CC", border=1, border_color="BFBFBF", num_format="0", align="left"),
        "list_head": f(bold=True),
        "list": f(),
    }
    for p, colour in PRIORITY_COLOUR.items():
        fmt["h_" + p] = f(bold=True, font_color="FFFFFF", bg_color=colour, text_wrap=True, align="center",
                          valign="vcenter", border=1, border_color="BFBFBF")

    ws_a = wb.add_worksheet("Asset Inventory")
    ws_z = wb.add_worksheet("Zones")
    ws_c = wb.add_worksheet("Conduits")
    ws_s = wb.add_worksheet("Summary")
    ws_al = wb.add_worksheet("Action list")
    ws_g = wb.add_worksheet("Field Guide")
    ws_l = wb.add_worksheet("Lists")
    ws_rm = wb.add_worksheet("Cat_RM")
    ws_mm = wb.add_worksheet("Cat_MM")
    wb.define_name("AsOf", "=IF(Summary!$B$6=\"\",TODAY(),Summary!$B$6)")
    wb.define_name("ReviewD", f"=IF(N(Summary!$B$7)>0,Summary!$B$7,{REG['review_days']})")
    wb.define_name("BackupD", f"=IF(N(Summary!$B$8)>0,Summary!$B$8,{REG['backup_days']})")

    _lists(ws_l, fmt)
    _catalogue(ws_rm, ws_mm, fmt)
    _assets(wb, ws_a, fmt, f, reg, res, template, title_suffix, lang)
    _zones(ws_z, fmt, f, reg, res, template)
    _conduits(ws_c, fmt, f, reg, res, template)
    _summary(ws_s, fmt, reg, res, template)
    _action(ws_al, fmt, f, reg, res)
    _guide(ws_g, f, lang)
    for ws in (ws_a, ws_z, ws_c):
        ws.set_tab_color("#" + NAVY)
    for ws in (ws_s, ws_al):
        ws.set_tab_color("#A6A6A6")
        ws.protect("", {"autofilter": True, "sort": True, "format_columns": True})
    for ws in (ws_l, ws_rm, ws_mm):
        ws.hide()
    ws_a.activate()
    if shot:
        target = wb.get_worksheet_by_name(shot["sheet"])
        target.activate()
        target.set_first_sheet()
        for ws in wb.worksheets():
            if ws is not target:   # LibreOffice prints hidden sheets too: one tiny page each
                ws.hide()
                ws.print_area("A1:A1")
                ws.fit_to_pages(1, 1)
        for col in shot.get("hide", []):
            target.set_column(f"{col}:{col}", None, None, {"hidden": True})
        target.print_area(shot["area"])
        target.fit_to_pages(1, 1)
    wb.close()
    del st
    return res


# ---------------------------------------------------------------- template example rows
def _example_asset() -> dict:
    a = {c["key"]: c.get("example") for c in COLS if c["kind"] != "auto"}
    a["level"] = 1
    a["verified"] = dt.date.fromisoformat(a["verified"])
    a["backup_date"] = dt.date.fromisoformat(a["backup_date"])
    return a


def _example_zones():
    return [{"name": "Control Systems", "level_from": 1, "level_to": 2, "sis": "No",
             "purpose": "PLCs, HMIs and the engineering workstation for Unit 1", "target_sl": "SL 2",
             "owner": "Operations - Unit 1", "notes": None},
            {"name": "Safety Systems (SIS)", "level_from": 1, "level_to": 1, "sis": "Yes",
             "purpose": "Safety controllers, separated from basic control", "target_sl": "SL 3",
             "owner": "Process safety", "notes": None}]


def _example_conduits():
    return [{"id": "C-01", "zone_a": "Control Systems", "zone_b": "Safety Systems (SIS)",
             "protocols": "Safe Ethernet (read only)", "purpose": "SIS status to the HMIs", "path": "Firewall",
             "remote": "None", "notes": None}]


# ---------------------------------------------------------------- Lists and catalogue
def _lists(ws, fmt):
    cols = {"A": ("Role", [r["id"] for r in ROLES]), "B": ("Purdue Level", [x["value"] for x in LEVELS]),
            "C": ("Criticality", LISTS["criticality"]), "D": ("Status", LISTS["status"]),
            "E": ("Source", LISTS["source"]), "F": ("Logging", LISTS["logging"]),
            "G": ("Manufacturer", LISTS["manufacturer"]), "H": ("OS", LISTS["os"]),
            "I": ("Protocols", LISTS["protocols"]), "J": ("Backup", LISTS["backup"]),
            "K": ("Role holds program (B1)", ["Yes" if r["holds_program"] else "No" for r in ROLES]),
            "L": ("Purdue number", [x["level"] for x in LEVELS]),
            "M": ("Purdue order", list(range(len(LEVELS)))),
            "N": ("Conduit path", LISTS["path"]), "O": ("Remote access", LISTS["remote"]),
            "P": ("Yes/No", LISTS["yesno"]), "Q": ("Default password changed", LISTS["passwords"])}
    for col, (head, vals) in cols.items():
        ws.write(f"{col}1", head, fmt["list_head"])
        for i, v in enumerate(vals, 2):
            ws.write(f"{col}{i}", v, fmt["list"])
    for i, c in enumerate(REG["checks"] + REG["conduit_checks"], 2):
        ws.write(f"R{i}", c["code"])
        ws.write(f"S{i}", c["en"])
        ws.write(f"T{i}", ", ".join(c["otcc"]))
        ws.write(f"U{i}", "Asset" if c in REG["checks"] else "Conduit")
    for col, head in zip("RSTU", ("Check", "Check name", "OTCC", "Applies to"), strict=True):
        ws.write(f"{col}1", head, fmt["list_head"])
    ws.write("W1", "Notes", fmt["list_head"])
    ws.write("W2", "Columns K to U feed the checks. Purdue number and order must stay next to the level names in "
                   "column B. Zone names come from the Zones sheet.")
    ws.write("W3", "Add a value at the bottom of any list column and it appears in the drop-down.")
    ws.set_column("A:J", 26)
    ws.set_column("K:K", 24)
    ws.set_column("L:M", 14)
    ws.set_column("N:Q", 24)
    ws.set_column("R:R", 14)
    ws.set_column("S:S", 34)
    ws.set_column("T:U", 14)
    ws.set_column("W:W", 70)


def _catalogue(rm, mm, fmt):
    rm.write_row(0, 0, ["Role", "Manufacturer"], fmt["list_head"])
    mm.write_row(0, 0, ["Key (Role|Manufacturer)", "Model"], fmt["list_head"])
    mm.write_row(0, 3, ["Manufacturer", "Model (all roles)"], fmt["list_head"])
    cat = catalogue()
    r = q = 1
    by_maker: dict[str, list[str]] = {}
    for role, makers in cat.items():
        for maker, models in makers.items():
            rm.write_row(r, 0, [role, maker])
            r += 1
            for m in models:
                mm.write_row(q, 0, [f"{role}|{maker}", m])
                q += 1
                if m not in by_maker.setdefault(maker, []):
                    by_maker[maker].append(m)
    q = 1
    for maker in sorted(by_maker, key=str.casefold):
        for m in by_maker[maker]:
            mm.write_row(q, 3, [maker, m])
            q += 1
    for ws, cols in ((rm, "A:B"), (mm, "A:B")):
        ws.set_column(cols, 40)
        ws.freeze_panes(1, 0)
    mm.set_column("D:E", 40)


# ---------------------------------------------------------------- Asset Inventory
def _assets(wb, ws, fmt, f, reg, res, template, title_suffix, lang):
    ST, VF, BD, ZFD = L["status"], L["verified"], L["backup_date"], L["zfound"]
    ws.write("A1", "OT Asset Inventory" + title_suffix, fmt["title"])
    ws.write("A2", "Fill one row per asset starting at row 5. Header colours = priority: red = High (CISA's 14 "
                   "high-priority attributes), amber = Medium, navy = Taxonomy, purple = Security (for checks P1, R1, B2, U1), "
                   "green = Low / Tracking. Blank High cells turn pink. Completeness % counts the 14 High fields that are "
                   "filled and not 'Unknown'.", fmt["note"])
    ws.write("A3", "Based on: CISA et al., 'Foundations for OT Cybersecurity: Asset Inventory Guidance for Owners and "
                   "Operators', 13 Aug 2025 (Appendix A, Table 1). Purdue Level and Security Zone (ISA/IEC 62443) are "
                   "separate columns. Checks and zones follow ot-asset-register-kit (OTCC-1:2022 links are unofficial "
                   "summaries).", fmt["note"])
    help_key = "help_" + lang
    for i, c in enumerate(COLS):
        ws.write(3, i, c["en"], fmt["h_" + c["priority"]])
        ws.write_comment(3, i, f"[{c['priority']}] {c[help_key]}", {"author": "OT Asset Inventory", "x_scale": 2.2,
                                                                     "y_scale": 1.6})
        ws.set_column(i, i, c["width"])
    for col, head, tip in ((ISS, "Issues", "[Auto] Number of checks this asset fails. See the Field Guide for what "
                                             "each check means."),
                           (RES, "Check results", "[Auto] The checks this asset fails, by code. Fix these first, High "
                                                   "criticality first (see the Action list sheet).")):
        ws.write(f"{col}4", head, fmt["h_Auto"])
        ws.write_comment(f"{col}4", tip, {"author": "OT Asset Inventory", "x_scale": 2.2})
    ws.set_column(f"{ISS}:{ISS}", 8)
    ws.set_column(f"{RES}:{RES}", 48)
    ws.set_column(f"{L['active']}:{KEYCOL}", 13, fmt["hidden"], {"hidden": True})
    _set_row(ws, 3, 32)
    ws.freeze_panes(4, 2)
    ws.autofilter(f"A4:{RES}{LAST}")
    rows = res["assets"]
    zone_by = {checks._k(z["name"]): z for z in reg["zones"] if not checks._blank(z.get("name"))}
    role_by = {checks._k(r["id"]): r for r in ROLES}
    for i in range(ASSET_ROWS):
        r = FIRST + i
        e = rows[i] if i < len(rows) else None
        a = e["asset"] if e else {}
        ex = template and e is not None
        cf, cd, cp = (fmt["ex"], fmt["ex_d"], fmt["ex_p"]) if ex else (fmt["cell"], fmt["cell_d"], fmt["cell_p"])
        cn = fmt["ex_n"] if ex else fmt["cell_n"]
        for j, c in enumerate(COLS):
            k = c["key"]
            if k == "completeness":
                continue
            v = a.get(k)
            if k == "level":
                v = level_label(v)
            if v is None or v == "":
                ws.write_blank(r - 1, j, None, cd if c["kind"] == "date" else cn if c["kind"] == "number" else cf)
            elif c["kind"] == "date":
                ws.write_datetime(r - 1, j, dt.datetime.combine(to_date(v), dt.time()), cd)
            elif c["kind"] == "number" and _is_number(v):
                ws.write_number(r - 1, j, float(v), cn)
            else:
                ws.write_string(r - 1, j, _s(v), cf)
        comp = e["completeness"] if e else None
        ws.write_formula(f"{L['completeness']}{r}", f'=IF($A{r}="","",(COUNTA(A{r}:F{r},H{r}:I{r},M{r}:P{r},R{r}:S{r})'
                                  f'-COUNTIF(A{r}:F{r},"Unknown")-COUNTIF(H{r}:I{r},"Unknown")'
                                  f'-COUNTIF(M{r}:P{r},"Unknown")-COUNTIF(R{r}:S{r},"Unknown"))/14)',
                         cp, comp if comp is not None else "")
        act = bool(e and e["active"])
        zname = checks._k(a.get("zone"))
        z = zone_by.get(zname)
        role = role_by.get(checks._k(a.get("role")), {})
        zm = f"MATCH($L{r},{ZNAMES},0)"
        lv = checks.to_level(a.get("level"))
        zf = checks.to_level(z.get("level_from")) if z else None
        zt = checks.to_level(z.get("level_to")) if z else None
        vals = {
            "active": (f'=IF(AND(OR($A{r}<>"",$B{r}<>"",$C{r}<>""),${ST}{r}<>"Decommissioned"),1,0)', int(act)),
            "level_n": (f'=IFERROR(INDEX({PNUM},MATCH($K{r},{PNAME},0)),"")', lv if lv is not None else ""),
            "zfound": (f'=IF($L{r}="",0,IF(ISNA({zm}),0,1))', int(z is not None)),
            "zfrom": (f'=IF(${ZFD}{r}=1,IFERROR(INDEX({PNUM},MATCH(INDEX(Zones!$B${ZF}:$B${ZL},{zm}),{PNAME},0)),""),"")',
                      zf if zf is not None else ""),
            "zto": (f'=IF(${ZFD}{r}=1,IFERROR(INDEX({PNUM},MATCH(INDEX(Zones!$C${ZF}:$C${ZL},{zm}),{PNAME},0)),""),"")',
                    zt if zt is not None else ""),
            "zsis": (f'=IF(${ZFD}{r}=1,IF(INDEX(Zones!$D${ZF}:$D${ZL},{zm})="Yes",1,0),0)',
                     int(bool(z) and checks._k(z.get("sis")) == "yes")),
            "holds": (f'=IF($C{r}="",0,IF(IFERROR(INDEX(Lists!$K$2:$K$58,MATCH($C{r},Lists!$A$2:$A$58,0)),"No")'
                      f'="Yes",1,0))', int(bool(role.get("holds_program")))),
        }
        for k, (formula, v) in vals.items():
            ws.write_formula(f"{L[k]}{r}", formula, fmt["hidden"], _num(v))
        on = f"${L['active']}{r}=1"
        cond = {
            "D1": f'OR($A{r}="",$B{r}="",$C{r}="",$K{r}="",$L{r}="")',
            "D2": f'$A{r}<>"",COUNTIF($A${FIRST}:$A${LAST},$A{r})>1',
            "D3": f'$H{r}<>"",COUNTIF($H${FIRST}:$H${LAST},$H{r})>1',
            "O1": f'$Q{r}=""',
            "C1": f'$O{r}=""',
            "V1": f'OR(${VF}{r}="",${VF}{r}<AsOf-ReviewD)',
            "S1": f'ISNUMBER(SEARCH("EOL",$F{r}))',
            "P1": f'${L["passwords"]}{r}="No"',
            "R1": f'${L["remote"]}{r}="Direct vendor access"',
            "B1": f'${L["holds"]}{r}=1,OR($T{r}="",$T{r}="None",$T{r}="Unknown")',
            "B2": f'$T{r}<>"",$T{r}<>"None",$T{r}<>"Unknown",$T{r}<>"N/A",OR(${BD}{r}="",${BD}{r}<AsOf-BackupD)',
            "L1": f'$S{r}="None"',
            "U1": f'IFERROR(--${L["vulns"]}{r},0)>0',
            "Z2": f'$C{r}="Safety Controller (SIS)",${ZFD}{r}=1,${L["zsis"]}{r}=0',
            "Z3": f'$L{r}<>"",${ZFD}{r}=0',
        }
        flags = e["flags"] if e else {}
        for code in FLAGS:
            if code == "Z1":
                lv_, zf_, zt_ = L["level_n"], L["zfrom"], L["zto"]
                formula = (f'=IF(AND({on},ISNUMBER(${lv_}{r}),ISNUMBER(${zf_}{r}),ISNUMBER(${zt_}{r}),$C{r}<>"Firewall",'
                           f'$C{r}<>"Router"),IF(OR(${lv_}{r}<${zf_}{r},${lv_}{r}>${zt_}{r}),1,0),0)')
            else:
                formula = f"=IF(AND({on},{cond[code]}),1,0)"
            ws.write_formula(f"{FCOL[code]}{r}", formula, fmt["hidden"], int(bool(flags.get(code))))
        ws.write_formula(f"{ISS}{r}", f'=IF({on},SUM(${FCOL[FLAGS[0]]}{r}:${FCOL[FLAGS[-1]]}{r}),"")', cf,
                         e["issues"] if act else "")
        parts = "&".join(f'IF(${FCOL[k]}{r}=1,"; {k} "&Lists!$S${CHECK_NAME_ROW[k]},"")' for k in FLAGS)
        text = "; ".join(f"{k} {_check_name(k)}" for k in e["codes"]) if act else ""
        ws.write_formula(f"{RES}{r}", f'=IF({on},MID({parts},3,900),"")', cf, text)
        key = e["crit_rank"] * 100000 + r if (act and e["issues"] > 0) else ""
        ws.write_formula(f"{KEYCOL}{r}", f'=IF(AND({on},N(${ISS}{r})>0),IF($O{r}="High",1,IF($O{r}="Medium",2,'
                                         f'IF($O{r}="Low",3,4)))*100000+ROW(),"")', fmt["hidden"], key)
    # drop-downs
    dv = {"C": "=Lists!$A$2:$A$58", "K": f"={PNAME}", "L": f"={ZNAMES}", L["source"]: "=Lists!$E$2:$E$37",
          "S": "=Lists!$F$2:$F$37", "F": "=Lists!$H$2:$H$52", "M": "=Lists!$I$2:$I$57", "T": "=Lists!$J$2:$J$39",
          L["passwords"]: "=Lists!$Q$2:$Q$20", L["remote"]: "=Lists!$O$2:$O$20"}
    for col, src in dv.items():
        ws.data_validation(f"{col}{FIRST}:{col}{LAST}", {"validate": "list", "source": src, "show_error": False})
    for col, src in (("O", "=Lists!$C$2:$C$34"), (ST, "=Lists!$D$2:$D$36")):
        ws.data_validation(f"{col}{FIRST}:{col}{LAST}", {"validate": "list", "source": src,
                                                          "error_message": "Pick a value from the list (edit the Lists sheet to add options)."})
    ws.data_validation(f"D{FIRST}:D{LAST}", {"validate": "list", "show_error": False, "source":
                       '=IF(OR($C5="",COUNTIF(Cat_RM!$A:$A,$C5)=0),Lists!$G$2:$G$84,OFFSET(Cat_RM!$B$1,'
                       'MATCH($C5,Cat_RM!$A:$A,0)-1,0,COUNTIF(Cat_RM!$A:$A,$C5),1))'})
    ws.data_validation(f"E{FIRST}:E{LAST}", {"validate": "list", "show_error": False, "source":
                       '=IF(COUNTIF(Cat_MM!$A:$A,$C5&"|"&$D5)>0,OFFSET(Cat_MM!$B$1,MATCH($C5&"|"&$D5,Cat_MM!$A:$A,0)-1,'
                       '0,COUNTIF(Cat_MM!$A:$A,$C5&"|"&$D5),1),OFFSET(Cat_MM!$E$1,MATCH($D5,Cat_MM!$D:$D,0)-1,0,'
                       'COUNTIF(Cat_MM!$D:$D,$D5),1))'})
    for col in (VF, BD):
        ws.data_validation(f"{col}{FIRST}:{col}{LAST}", {"validate": "date", "criteria": "between",
                                                         "minimum": dt.date(2000, 1, 1), "maximum": "=TODAY()+1",
                                                         "error_message": "Enter a date between 2000 and today."})
    ws.data_validation(f"{L['vulns']}{FIRST}:{L['vulns']}{LAST}", {"validate": "integer", "criteria": ">=", "value": 0,
                                                                  "error_message": "Enter a whole number: 0 or more."})
    # conditional formats
    pink = f(bg_color="FCE4E4")
    for col in "BCDEFHIMNOPRS":
        ws.conditional_format(f"{col}{FIRST}:{col}{LAST}", {"type": "formula", "criteria": f'=AND($A5<>"",{col}5="")',
                                                           "format": pink})
    ws.conditional_format(f"A{FIRST}:A{LAST}", {"type": "formula", "criteria": f'=AND($A5="",COUNTA($B5:${VF}5)>0)',
                                                "format": pink})
    ws.conditional_format(f"O{FIRST}:O{LAST}", {"type": "cell", "criteria": "==", "value": '"High"',
                                                "format": f(bold=True, font_color="C00000")})
    CP = L["completeness"]
    for crit, colour in ((f'=AND({CP}5<>"",{CP}5=1)', "C6EFCE"), (f'=AND({CP}5<>"",{CP}5>=0.7)', "FFEB9C"),
                         (f'=AND({CP}5<>"",{CP}5<0.7)', "FFC7CE")):
        ws.conditional_format(f"{CP}{FIRST}:{CP}{LAST}", {"type": "formula", "criteria": crit, "format": f(bg_color=colour),
                                                    "stop_if_true": True})
    ws.conditional_format(f"{VF}{FIRST}:{VF}{LAST}", {"type": "formula",
                                                      "criteria": f'=AND($A5<>"",OR({VF}5="",{VF}5<AsOf-ReviewD))',
                                                "format": f(bg_color="FFE0B2")})
    ws.conditional_format(f"{BD}{FIRST}:{BD}{LAST}", {"type": "formula", "criteria":
                          f'=AND($A5<>"",$T5<>"",$T5<>"None",$T5<>"Unknown",$T5<>"N/A",OR({BD}5="",{BD}5<AsOf-BackupD))',
                                                      "format": f(bg_color="FFE0B2")})
    for col, crit in ((L["passwords"], f'={L["passwords"]}5="No"'), (L["remote"], f'={L["remote"]}5="Direct vendor access"'),
                      (L["vulns"], f'=IFERROR(--{L["vulns"]}5,0)>0')):
        ws.conditional_format(f"{col}{FIRST}:{col}{LAST}", {"type": "formula", "criteria": crit,
                                                            "format": f(bg_color="FCE4D6", font_color="9C0006")})
    ws.conditional_format(f"{ISS}{FIRST}:{ISS}{LAST}", {"type": "cell", "criteria": ">", "value": 0,
                                                  "format": f(bg_color="FCE4D6", font_color="9C0006", bold=True)})
    ws.conditional_format(f"A{FIRST}:{LASTCOL}{LAST}", {"type": "formula", "criteria": f'=${ST}5="Decommissioned"',
                                                "format": f(font_color="A6A6A6", italic=True)})
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(3)
    ws.print_area(f"A1:{RES}{FIRST - 1 + max(len(rows) + 5, 40)}")


def _is_number(v) -> bool:
    try:
        float(_s(v))
        return True
    except ValueError:
        return False


def _num(v):
    if isinstance(v, bool):
        return int(v)
    return v


def _check_name(code):
    return next(c["en"] for c in REG["checks"] + REG["conduit_checks"] if c["code"] == code)


def _zlevel(zcell, col, table):
    return f'IFERROR(INDEX({table},MATCH(INDEX(Zones!${col}${ZF}:${col}${ZL},MATCH({zcell},{ZNAMES},0)),{PNAME},0)),"")'


# ---------------------------------------------------------------- Zones
def _zones(ws, fmt, f, reg, res, template):
    ws.write("A1", "Zones", fmt["title"])
    ws.write("A2", "One row per security zone (IEC 62443): a group of assets with the same security needs, usually a "
                   "network segment behind a firewall. The names here fill the Security Zone drop-down on Asset Inventory.",
             fmt["note"])
    cols = REG["zone_columns"]
    for i, c in enumerate(cols):
        ws.write(3, i, c["en"], fmt["h_" + c["style"]])
        ws.set_column(i, i, c["width"])
    for i, (h, w) in enumerate((("Assets", 9), ("High criticality", 11), ("Assets with issues", 11)), len(cols)):
        ws.write(3, i, h, fmt["h_Auto"])
        ws.set_column(i, i, w)
    _set_row(ws, 3, 32)
    ws.freeze_panes(4, 1)
    ws.autofilter(f"A4:K{ZL}")
    zrows = res["zones"]
    for i in range(ZONE_ROWS):
        r = ZF + i
        zr = zrows[i] if i < len(zrows) else None
        z = zr["zone"] if zr else {}
        cf = fmt["ex"] if (template and zr) else fmt["cell"]
        for j, c in enumerate(cols):
            v = z.get(c["key"])
            if c["key"] in ("level_from", "level_to"):
                v = level_label(v)
            if v is None or v == "":
                ws.write_blank(r - 1, j, None, cf)
            else:
                ws.write_string(r - 1, j, _s(v), cf)
        named = bool(zr) and not checks._blank(z.get("name"))
        act = rng(L["active"])
        zc = f"{AI}$L${FIRST}:$L${LAST}"
        ws.write_formula(f"I{r}", f'=IF($A{r}="","",COUNTIFS({zc},$A{r},{act},1))', fmt["cell"],
                         zr["assets"] if named else "")
        ws.write_formula(f"J{r}", f'=IF($A{r}="","",COUNTIFS({zc},$A{r},{act},1,{AI}$O${FIRST}:$O${LAST},"High"))',
                         fmt["cell"], zr["high"] if named else "")
        ws.write_formula(f"K{r}", f'=IF($A{r}="","",COUNTIFS({zc},$A{r},{act},1,{rng(ISS)},">0"))',
                         fmt["cell"], zr["with_issues"] if named else "")
    ws.data_validation(f"B{ZF}:C{ZL}", {"validate": "list", "source": f"={PNAME}", "show_error": False})
    ws.data_validation(f"D{ZF}:D{ZL}", {"validate": "list", "source": "=Lists!$P$2:$P$3"})
    pink = f(bg_color="FCE4E4")
    for col in "BC":
        ws.conditional_format(f"{col}{ZF}:{col}{ZL}", {"type": "formula", "criteria": f'=AND($A5<>"",{col}5="")',
                                                       "format": pink})
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.print_area(f"A1:K{ZF - 1 + max(len(zrows) + 3, 15)}")


# ---------------------------------------------------------------- Conduits
def _conduits(ws, fmt, f, reg, res, template):
    ws.write("A1", "Conduits", fmt["title"])
    ws.write("A2", "One row per allowed connection between two zones. Checks K1 to K4 run on every row.", fmt["note"])
    cols = REG["conduit_columns"]
    for i, c in enumerate(cols):
        ws.write(3, i, c["en"], fmt["h_" + c["style"]])
        ws.set_column(i, i, c["width"])
    ws.write(3, 8, "Issues", fmt["h_Auto"])
    ws.set_column(8, 8, 8)
    ws.write(3, 9, "Check results", fmt["h_Auto"])
    ws.set_column(9, 9, 44)
    ws.set_column("L:V", 10, fmt["hidden"], {"hidden": True})
    _set_row(ws, 3, 32)
    ws.freeze_panes(4, 1)
    ws.autofilter(f"A4:J{CL}")
    crows = res["conduits"]
    zone_by = {checks._k(z["name"]): z for z in reg["zones"] if not checks._blank(z.get("name"))}
    for i in range(CONDUIT_ROWS):
        r = CF + i
        cr = crows[i] if i < len(crows) else None
        c = cr["conduit"] if cr else {}
        cf = fmt["ex"] if (template and cr) else fmt["cell"]
        for j, col in enumerate(cols):
            v = c.get(col["key"])
            if v is None or v == "":
                ws.write_blank(r - 1, j, None, cf)
            else:
                ws.write_string(r - 1, j, _s(v), cf)
        za = zone_by.get(checks._k(c.get("zone_a"))) if cr else None
        zb = zone_by.get(checks._k(c.get("zone_b"))) if cr else None

        def lv(z, k, idx):
            if not z:
                return ""
            x = checks.level_index(z.get(k)) if idx else checks.to_level(z.get(k))
            return "" if x is None else x

        act = bool(cr and cr["active"])
        vals = {
            "L": (f'=IF(OR($A{r}<>"",$B{r}<>"",$C{r}<>""),1,0)', int(act)),
            "M": ("=" + _zlevel(f"$B{r}", "B", PIDX), lv(za, "level_from", True)),
            "N": ("=" + _zlevel(f"$B{r}", "C", PIDX), lv(za, "level_to", True)),
            "O": ("=" + _zlevel(f"$C{r}", "B", PIDX), lv(zb, "level_from", True)),
            "P": ("=" + _zlevel(f"$C{r}", "C", PIDX), lv(zb, "level_to", True)),
            "Q": ("=" + _zlevel(f"$B{r}", "B", PNUM), lv(za, "level_from", False)),
            "R": ("=" + _zlevel(f"$C{r}", "B", PNUM), lv(zb, "level_from", False)),
        }
        on = f"$L{r}=1"
        flags = cr["flags"] if cr else {}
        vals["S"] = (f'=IF(AND({on},ISNUMBER($M{r}),ISNUMBER($N{r}),ISNUMBER($O{r}),ISNUMBER($P{r})),'
                     f'IF(AND(MAX($O{r}-$N{r},$M{r}-$P{r})>1,OR($F{r}="",$F{r}="None",$F{r}="Unknown")),1,0),0)',
                     int(bool(flags.get("K1"))))
        vals["T"] = (f'=IF(AND({on},$G{r}="Direct vendor access"),1,0)', int(bool(flags.get("K2"))))
        vals["U"] = (f'=IF(AND({on},$E{r}=""),1,0)', int(bool(flags.get("K3"))))
        vals["V"] = (f'=IF(AND({on},ISNUMBER($Q{r}),ISNUMBER($R{r})),'
                     f'IF(OR(AND($Q{r}=5,$R{r}<=3),AND($R{r}=5,$Q{r}<=3)),1,0),0)', int(bool(flags.get("K4"))))
        for col, (formula, v) in vals.items():
            ws.write_formula(f"{col}{r}", formula, fmt["hidden"], v)
        ws.write_formula(f"I{r}", f'=IF($L{r}=1,SUM($S{r}:$V{r}),"")', fmt["cell"], cr["issues"] if act else "")
        parts = "&".join(f'IF(${CCOL[k]}{r}=1,"; {k} "&Lists!$S${CHECK_NAME_ROW[k]},"")' for k in CCOL)
        text = "; ".join(f"{k} {_check_name(k)}" for k in cr["codes"]) if act else ""
        ws.write_formula(f"J{r}", f'=IF($L{r}=1,MID({parts},3,500),"")', fmt["cell"], text)
    ws.data_validation(f"B{CF}:C{CL}", {"validate": "list", "source": f"={ZNAMES}", "show_error": False})
    ws.data_validation(f"F{CF}:F{CL}", {"validate": "list", "source": "=Lists!$N$2:$N$20", "show_error": False})
    ws.data_validation(f"G{CF}:G{CL}", {"validate": "list", "source": "=Lists!$O$2:$O$20", "show_error": False})
    ws.conditional_format(f"I{CF}:I{CL}", {"type": "cell", "criteria": ">", "value": 0,
                                           "format": f(bg_color="FCE4D6", font_color="9C0006", bold=True)})
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.print_area(f"A1:J{CF - 1 + max(len(crows) + 3, 15)}")


# ---------------------------------------------------------------- Summary
def summary_rows(reg, res):
    """(kind, label, formula, value, extra) for every Summary row after the settings block."""
    A = rng("A")
    notdec = f'{rng(L["status"])},"<>Decommissioned"'
    assets = reg["assets"]
    k, blank = checks._k, checks._blank
    rows_ = res["assets"]

    def cnt_val(key, val):
        return sum(1 for a in assets if not blank(a.get("id")) and (blank(a.get(key)) if val == "" else
                                                                    k(_cell(a, key)) == k(val)))

    def cnt(col, key, val):
        return ("I", val if val else "(blank)", f'=COUNTIFS({A},"<>",{rng(col)},"{val}")', cnt_val(key, val), None)

    def in_scope(a):
        return not blank(a.get("id")) and k(a.get("status")) != "decommissioned"

    def nub(col, key):
        base = f'{A},"<>",{rng("O")},"High",{notdec},{rng(col)}'
        v = sum(1 for a in assets if in_scope(a) and k(a.get("criticality")) == "high"
                and k(a.get(key)) in ("", "none", "unknown"))
        return f'=COUNTIFS({base},"None")+COUNTIFS({base},"Unknown")+COUNTIFS({base},"")', v

    t = res["totals"]
    out = [("H", "Key metrics", "Value", None, None)]
    out.append(("I", "Total assets (all rows with an Asset ID)", f"=COUNTA({A})",
                sum(1 for a in assets if not blank(a.get("id"))), None))
    out.append(("I", "In scope (not Decommissioned)", f'=COUNTIFS({A},"<>",{notdec})', sum(1 for a in assets if in_scope(a)),
                None))
    out.append(("I", "Active assets", f'=COUNTIFS({A},"<>",{rng(L["status"])},"Active")', cnt_val("status", "Active"), None))
    comp = [r["completeness"] for r in rows_ if r["completeness"] is not None]
    out.append(("P", "Average completeness (14 high-priority fields)", f'=IFERROR(AVERAGE({rng(L["completeness"])}),0)',
                math.fsum(comp) / len(comp) if comp else 0, None))
    out.append(("I", "Assets 100% complete", f'=COUNTIFS({A},"<>",{rng(L["completeness"])},1)',
                sum(1 for c in comp if abs(c - 1) < 1e-12), None))
    out.append(("I", "Assets with at least one issue", f'=COUNTIF({rng(ISS)},">0")', t["with_issues"], None))
    out.append(("I", "High-criticality assets (in scope)", f'=COUNTIFS({A},"<>",{rng("O")},"High",{notdec})',
                sum(1 for a in assets if in_scope(a) and k(a.get("criticality")) == "high"), None))
    out.append(("I", "High-criticality assets with issues", f'=COUNTIFS({rng("O")},"High",{rng(ISS)},">0")',
                t["high_with_issues"], None))
    f_, v = nub("S", "logging")
    out.append(("I", "High-criticality with no logging (None, Unknown or blank)", f_, v, None))
    f_, v = nub("T", "backup")
    out.append(("I", "High-criticality with no backup (None, Unknown or blank)", f_, v, None))
    out.append(("I", "Rows with data but no Asset ID (not counted anywhere else)",
                f'=SUMPRODUCT(({rng("A")}="")*((({rng("B")}<>"")+({rng("C")}<>"")+({rng("H")}<>""))>0))',
                sum(1 for a in assets if blank(a.get("id")) and not (blank(a.get("hostname")) and blank(a.get("role"))
                                                                     and blank(a.get("ip")))), None))
    out.append(("I", "Zones defined", f"=COUNTA(Zones!$A${ZF}:$A${ZL})", t["zones"], None))
    out.append(("I", "Conduits", f"=SUM(Conduits!$L${CF}:$L${CL})", t["conduits"], None))
    out.append(("I", "Conduits with issues", f'=COUNTIF(Conduits!$I${CF}:$I${CL},">0")', t["conduits_with_issues"], None))
    out.append(("B",))
    out.append(("H", "Check results", "Fails", "OTCC (unofficial)", None))
    for c in REG["checks"]:
        out.append(("I", f"{c['code']} {c['en']} (assets)", f"=SUM({rng(FCOL[c['code']])})", t["count"][c["code"]],
                    ", ".join(c["otcc"])))
    for c in REG["conduit_checks"]:
        col = CCOL[c["code"]]
        out.append(("I", f"{c['code']} {c['en']} (conduits)", f"=SUM(Conduits!${col}${CF}:${col}${CL})",
                    t["count"][c["code"]], ", ".join(c["otcc"])))
    out.append(("B",))
    out.append(("H", "By criticality", "Assets", None, None))
    for val in LISTS["criticality"]:
        out.append(cnt("O", "criticality", val))
    out.append(cnt("O", "criticality", ""))
    out.append(("B",))
    out.append(("H", "By Purdue level", "Assets", None, None))
    for x in LEVELS:
        out.append(cnt("K", "level", x["value"]))
    out.append(cnt("K", "level", ""))
    out.append(("B",))
    out.append(("H", "By security zone (from the Zones sheet)", "Assets", None, None))
    for i in range(20):
        z = reg["zones"][i] if i < len(reg["zones"]) else {}
        name = _s(z.get("name"))
        out.append(("Z", ZF + i, name, cnt_val("zone", name) if name else "", None))
    out.append(cnt("L", "zone", ""))
    out.append(("B",))
    out.append(("H", "By role / type", "Assets", None, None))
    for r in ROLES:
        out.append(cnt("C", "role", r["id"]))
    out.append(cnt("C", "role", ""))
    out.append(("B",))
    out.append(("H", "By status", "Assets", None, None))
    for val in LISTS["status"]:
        out.append(cnt(L["status"], "status", val))
    out.append(cnt(L["status"], "status", ""))
    out.append(("B",))
    out.append(("H", "Missing high-priority fields", "Assets missing it", None, None))
    for c in COLS:
        if c["priority"] == "High" and c["key"] != "id":
            x = cnt(L[c["key"]], c["key"], "")
            out.append(("I", c["en"], x[2], x[3], None))
    return out


def _cell(a, key):
    return level_label(a.get(key)) if key == "level" else a.get(key)


SUMMARY_FIRST = 10  # first row after the settings block


def _summary(ws, fmt, reg, res, template):
    st = res["settings"]
    ws.write("A1", "Inventory Summary", fmt["title"])
    ws.write("A2", "All numbers update automatically from the Asset Inventory, Zones and Conduits sheets. Delete the "
                   "example rows first. Risk metrics and checks leave out Decommissioned assets. The sheet is protected "
                   "without a password; only the yellow settings cells take typing.", fmt["note"])
    ws.write("A4", "Settings", fmt["sum_head"])
    ws.write("B4", "Your value", fmt["sum_head"])
    ws.write("A5", "Site", fmt["sum_lab"])
    if st["site"]:
        ws.write_string("B5", st["site"], fmt["sum_in"])
    else:
        ws.write_blank("B5", None, fmt["sum_in"])
    ws.write("A6", "As-of date for the checks (empty = today)", fmt["sum_lab"])
    if template:
        ws.write_blank("B6", None, fmt["sum_in_d"])
    else:
        ws.write_datetime("B6", dt.datetime.combine(st["asof"], dt.time()), fmt["sum_in_d"])
    ws.write("A7", "Review period in days (Last Verified, check V1)", fmt["sum_lab"])
    ws.write_number("B7", st["review_days"], fmt["sum_in_n"])
    ws.write("A8", "Backup period in days (Last Backup Date, check B2)", fmt["sum_lab"])
    ws.write_number("B8", st["backup_days"], fmt["sum_in_n"])
    ws.data_validation("B6", {"validate": "date", "criteria": "between", "minimum": dt.date(2000, 1, 1),
                              "maximum": dt.date(2100, 1, 1), "ignore_blank": True})
    for cell in ("B7", "B8"):
        ws.data_validation(cell, {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 3650})
    r = SUMMARY_FIRST
    for row in summary_rows(reg, res):
        kind = row[0]
        if kind == "H":
            ws.write(r - 1, 0, row[1], fmt["sum_head"])
            ws.write(r - 1, 1, row[2], fmt["sum_head"])
            if row[3]:
                ws.write(r - 1, 2, row[3], fmt["sum_head"])
        elif kind in ("I", "P"):
            ws.write(r - 1, 0, row[1], fmt["sum_lab"])
            ws.write_formula(r - 1, 1, row[2], fmt["sum_pct"] if kind == "P" else fmt["sum_num"], row[3])
            if row[4]:
                ws.write(r - 1, 2, row[4], fmt["sum_lab"])
        elif kind == "Z":
            i, name, v = row[1], row[2], row[3]
            ws.write_formula(r - 1, 0, f'=IF(Zones!$A${i}="","",Zones!$A${i})', fmt["sum_lab"], name)
            ws.write_formula(r - 1, 1, f'=IF(Zones!$A${i}="","",COUNTIFS({rng("A")},"<>",{rng("L")},Zones!$A${i}))',
                             fmt["sum_num"], v)
        r += 1
    ws.set_column("A:A", 58)
    ws.set_column("B:C", 18)


# ---------------------------------------------------------------- Action list
def _action(ws, fmt, f, reg, res):
    ws.write("A1", "Action list", fmt["title"])
    ws.write("A2", "Every in-scope asset that fails at least one check, High criticality first. It updates by itself: "
                   "copy it as values if you want to add your own tracking columns.", fmt["note"])
    heads = [("#", 5), ("Asset ID", 14), ("Hostname", 20), ("Asset Role / Type", 20), ("Security Zone", 22),
             ("Criticality", 11), ("Issues", 8), ("Check results", 60), ("Owner / Department", 22)]
    for i, (h, w) in enumerate(heads):
        ws.write(3, i, h, fmt["h_Auto"])
        ws.set_column(i, i, w)
    ws.set_column("J:K", 8, fmt["hidden"], {"hidden": True})
    _set_row(ws, 3, 32)
    ws.freeze_panes(4, 2)
    act = res["action"]
    rows_ = res["assets"]
    src = {"B": "A", "C": "B", "D": "C", "E": "L", "F": "O", "G": ISS, "H": RES, "I": "Q"}
    keymap = {"A": "id", "B": "hostname", "C": "role", "L": "zone", "O": "criticality", "Q": "owner"}
    for i in range(ASSET_ROWS):
        r = 5 + i
        x = act[i] if i < len(act) else None
        row = FIRST + rows_.index(x) if x else ""
        cf = fmt["cell"] if i < 300 else None
        ws.write_formula(f"J{r}", f'=IFERROR(SMALL({rng(KEYCOL)},ROW()-4),"")', fmt["hidden"],
                         x["crit_rank"] * 100000 + row if x else "")
        ws.write_formula(f"K{r}", f'=IF(J{r}="","",MOD(J{r},100000))', fmt["hidden"], row)
        ws.write_formula(f"A{r}", f'=IF(K{r}="","",ROW()-4)', cf, i + 1 if x else "")
        for col, s in src.items():
            if s == ISS:
                val = x["issues"] if x else ""
                ws.write_formula(f"{col}{r}", f'=IF($K{r}="","",INDEX({AI}${s}$1:${s}${LAST},$K{r}))', cf, val)
            else:
                if s == RES:
                    val = "; ".join(f"{k} {_check_name(k)}" for k in x["codes"]) if x else ""
                else:
                    val = _s(x["asset"].get(keymap[s])) if x else ""
                ws.write_formula(f"{col}{r}", f'=IF($K{r}="","",INDEX({AI}${s}$1:${s}${LAST},$K{r})&"")', cf, val)
    ws.conditional_format("F5:F1004", {"type": "formula", "criteria": '=$F5="High"',
                                       "format": f(bold=True, font_color="C00000")})
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(3)
    ws.print_area(f"A1:I{4 + max(len(act) + 3, 20)}")


# ---------------------------------------------------------------- Field Guide
def _lines(text, width):
    return max(1, math.ceil(len(_s(text)) * 1.1 / max(width, 1)))


def _guide(ws, f, lang):
    g = field_guide()[lang]
    ar = lang == "ar"
    al = {"align": "right"} if ar else {"align": "left"}
    head = f(bold=True, font_color="FFFFFF", bg_color=NAVY, text_wrap=True, valign="top")
    body = f(text_wrap=True, valign="top", border=1, border_color="BFBFBF", align="left")
    body_t = f(text_wrap=True, valign="top", border=1, border_color="BFBFBF", **al)
    tip = f(text_wrap=True, valign="top", **al)
    tip_b = f(text_wrap=True, valign="top", bold=True, **al)
    pri = {p: f(text_wrap=True, valign="top", border=1, border_color="BFBFBF", bold=True, font_color=c, align="left")
           for p, c in PRIORITY_COLOUR.items()}
    ws.set_column("A:A", 24)
    ws.set_column("B:B", 11)
    ws.set_column("C:C", 70)
    ws.set_column("D:D", 30)
    ws.freeze_panes(1, 0)
    for i, h in enumerate(("Column", "Priority", g["column_header"], "Example")):
        ws.write(0, i, h, head)
    r = 1
    for c in COLS:
        ex = c.get("example") or ""
        if c["key"] == "completeness":
            ex = "auto"
        ws.write(r, 0, c["en"], body)
        ws.write(r, 1, c["priority"], pri[c["priority"]])
        ws.write(r, 2, c["help_" + lang], body_t)
        ws.write(r, 3, ex, body)
        _set_row(ws, r, 13.5 * max(_lines(c["help_" + lang], 70), _lines(c["en"], 24)) + 2)
        r += 1
    r += 1
    for i, t in enumerate(g["tips"]):
        ws.merge_range(r, 0, r, 3, t, tip_b if i == 0 else tip)
        _set_row(ws, r, 13.5 * _lines(t, 135) + 3)
        r += 1
    r += 1

    def section(title, rows, header=None):
        nonlocal r
        ws.merge_range(r, 0, r, 3, title, tip_b)
        r += 1
        if header:
            for i, h in enumerate(header):
                ws.write(r, i, h, head)
            r += 1
        for row in rows:
            for i, v in enumerate(row):
                if i == 1 and v in pri:
                    ws.write(r, i, v, pri[v])
                else:
                    ws.write(r, i, v, body_t if i == 2 else body)
            _set_row(ws, r, 13.5 * max(_lines(row[2], 70), _lines(row[0], 24), _lines(row[3], 30)) + 2)
            r += 1
        r += 1

    section(g["zones_title"], g["zones"])
    section(g["conduits_title"], g["conduits"])
    section(g["checks_title"], [(f"{c['code']} {c['en']}", ", ".join(c["otcc"]), c["text_" + lang],
                                 "Asset" if c in REG["checks"] else "Conduit")
                                for c in REG["checks"] + REG["conduit_checks"]], g["checks_head"])
    ws.merge_range(r, 0, r, 3, g["security_note"], tip)
    _set_row(ws, r, 13.5 * _lines(g["security_note"], 135) + 3)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


# ---------------------------------------------------------------- CSV, page data, HTML
def register_csv(reg: dict) -> str:
    """The Asset Inventory sheet as CSV (UTF-8 with BOM so Excel shows Arabic), one row per asset."""
    out = io.StringIO()
    w = csv.writer(out, lineterminator="\r\n")
    cols = [c for c in COLS if c["kind"] != "auto"]
    w.writerow([c["en"] for c in cols])
    for a in reg["assets"]:
        row = []
        for c in cols:
            v = _cell(a, c["key"])
            if v is None:
                v = ""
            elif isinstance(v, (dt.date, dt.datetime)):
                v = v.isoformat()[:10]
            v = _s(v)
            if v[:1] in ("=", "+", "-", "@"):
                v = "'" + v
            row.append(v)
        w.writerow(row)
    return "\ufeff" + out.getvalue()


def web_data() -> dict:
    ctl = otcc_controls()
    used = sorted({x for c in REG["checks"] + REG["conduit_checks"] for x in c["otcc"]}
                  | {x["id"] for x in REG["otcc_links"]}, key=lambda s: [int(p) for p in s.split("-")])
    return {
        "version": VERSION,
        "columns": COLS,
        "zone_columns": REG["zone_columns"],
        "conduit_columns": REG["conduit_columns"],
        "lists": LISTS,
        "levels": LEVELS,
        "review_days": REG["review_days"],
        "backup_days": REG["backup_days"],
        "checks": REG["checks"],
        "conduit_checks": REG["conduit_checks"],
        "otcc_links": REG["otcc_links"],
        "automatic_sources": REG["automatic_sources"],
        "roles": ROLES,
        "otcc": {k: {"t": ctl[k]["title"], "ar": ctl[k]["title_ar"], "lv": ctl[k]["levels"]} for k in used},
        "glossary": glossary(),
        "p2i_roles": p2i.ROLE_TO_TYPE,
        "examples": {n: _jsonable(example(n)) for n in EXAMPLE_NAMES},
    }


def _jsonable(o):
    if isinstance(o, dict):
        return {k: _jsonable(v) for k, v in o.items()}
    if isinstance(o, list):
        return [_jsonable(v) for v in o]
    if isinstance(o, (dt.date, dt.datetime)):
        return o.isoformat()[:10]
    return o


def build_html() -> str:
    web = ROOT / "tools" / "web"
    tpl = (web / "template.html").read_text(encoding="utf-8")
    data = json.dumps(web_data(), ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return (tpl.replace("/*__STYLE__*/", (web / "style.css").read_text(encoding="utf-8"))
            .replace("/*__DATA__*/", "window.KIT=" + data + ";")
            .replace("/*__APP__*/", (web / "app.js").read_text(encoding="utf-8"))
            .replace("__VERSION__", VERSION))


# ---------------------------------------------------------------- main
EXAMPLE_TITLE = {"water-plant": " · example: water treatment plant (fictional)",
                 "factory": " · example: bottling factory (fictional)"}


def outputs(tmp: Path) -> dict[str, Path]:
    """Build every generated file into tmp; returns {relative path: built file}."""
    out = {}
    tmp.mkdir(parents=True, exist_ok=True)
    for lang, rel in TEMPLATES.items():
        p = tmp / Path(rel).name
        build_workbook(p, None, lang)
        out[rel] = p
    p = tmp / "ot-asset-register.html"
    p.write_text(build_html(), encoding="utf-8")
    out["kit/ot-asset-register.html"] = p
    p = tmp / "ot-asset-register-template.csv"
    p.write_text(register_csv({"assets": []}), encoding="utf-8")
    out["kit/ot-asset-register-template.csv"] = p
    for name in EXAMPLE_NAMES:
        reg = example(name)
        p = tmp / f"{name}.xlsx"
        build_workbook(p, reg, checks.settings_of(reg)["guide"], EXAMPLE_TITLE[name])
        out[f"examples/{name}.xlsx"] = p
        p = tmp / f"{name}-assets.csv"
        p.write_text(register_csv(reg), encoding="utf-8")
        out[f"examples/{name}-assets.csv"] = p
    return out


def _digest(path: Path) -> str:
    """Content hash of a built file. XLSX files are zips; compare their members, not zip timestamps."""
    import zipfile
    if path.suffix == ".xlsx":
        h = hashlib.sha256()
        with zipfile.ZipFile(path) as z:
            for n in sorted(z.namelist()):
                h.update(n.encode())
                h.update(z.read(n))
        return h.hexdigest()
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _explain(committed: Path, built: Path) -> None:
    """Print which parts of an XLSX changed, so a failed --check in CI shows why."""
    import zipfile
    with zipfile.ZipFile(committed) as a, zipfile.ZipFile(built) as b:
        names = sorted(set(a.namelist()) | set(b.namelist()))
        for n in names:
            x = a.read(n) if n in a.namelist() else b""
            y = b.read(n) if n in b.namelist() else b""
            if x != y:
                i = next((k for k in range(min(len(x), len(y))) if x[k] != y[k]), min(len(x), len(y)))
                print(f"  {committed.name}: {n} differs at byte {i}:")
                print("    committed:", x[max(0, i - 80):i + 80].decode("utf-8", "replace"))
                print("    built:    ", y[max(0, i - 80):i + 80].decode("utf-8", "replace"))


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--check", action="store_true", help="fail if the committed files are out of date")
    args = ap.parse_args(argv)
    import shutil
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        built = outputs(Path(td))
        stale = []
        for rel, p in built.items():
            dest = ROOT / rel
            if args.check:
                if not dest.exists() or _digest(dest) != _digest(p):
                    stale.append(rel)
                    if dest.exists() and dest.suffix == ".xlsx":
                        _explain(dest, p)
            else:
                dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(p, dest)
                print("wrote", rel)
        if args.check:
            if stale:
                print("Out of date (run python tools/build_kit.py):", *stale, sep="\n  ")
                return 1
            print("All built files are up to date.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
