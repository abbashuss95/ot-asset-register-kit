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
import sys
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

sys.path.insert(0, str(Path(__file__).resolve().parent))

import checks  # noqa: E402
import p2i  # noqa: E402
from kit_data import (  # noqa: E402
    ASSET_ROWS,
    CHANGE_ROWS,
    CONDUIT_ROWS,
    EXAMPLE_NAMES,
    LEVEL_ORDER,
    ROOT,
    ZONE_ROWS,
    asset_types,
    example,
    glossary,
    otcc_controls,
    register,
)

VERSION = "0.1.0"
KIT = ROOT / "kit"
EXAMPLES = ROOT / "examples"
FONT = "Arial"
NAVY, GREEN = "1F3864", "006C35"
INPUT, AUTO, HEAD2 = "FFF2CC", "EDEDED", "D9E1F2"
EPOCH = dt.date(1899, 12, 30)

# ---------------------------------------------------------------- layout
COLS = register()["columns"]
KEYS = [c["key"] for c in COLS]
L = {k: xl_col_to_name(i) for i, k in enumerate(KEYS)}           # input columns A..AB
_extra = ["zone_name", "otcc", "review_due", "issues_n", "issues",
          "active", "zfound", "zfrom", "zto", "zsis", "tbackup", "tsis", "tboundary"]
_extra += [f"f_{c}" for c in checks.ASSET_CHECKS] + ["key"]
for i, k in enumerate(_extra):
    L[k] = xl_col_to_name(len(KEYS) + i)
FIRST, LAST = 5, 4 + ASSET_ROWS            # Assets data rows (1-based)
ZF, ZL = 5, 4 + ZONE_ROWS
CF, CL = 5, 4 + CONDUIT_ROWS
TYPES = asset_types()
TF, TL = 5, 4 + len(TYPES)                 # Asset types rows
CHECK_ROW = {c["code"]: 5 + i for i, c in enumerate(register()["checks"])}
CCHECK_ROW = {c["code"]: 23 + i for i, c in enumerate(register()["conduit_checks"])}
LISTS = register()["lists"]
LIST_COL = {name: xl_col_to_name(i) for i, name in enumerate(
    ["lifecycle", "criticality", "yesno", "yesnona", "support", "remote", "backup", "source", "conduit_path",
     "levels", "language", "facility", "p2i_role", "p2i_type", "sl"])}
LANGS = ["English", "العربية"]


def rng(sheet: str, col: str, a: int, b: int) -> str:
    return f"'{sheet}'!${col}${a}:${col}${b}"


def A(col: str) -> str:   # whole Assets data column
    return rng("Assets", L[col], FIRST, LAST)


def list_ref(name: str) -> str:
    sizes = {"levels": len(register()["levels"]), "language": len(LANGS), "facility": 3, "sl": 4}
    n = sizes[name] if name in sizes else len(LISTS[name])
    col = LIST_COL[name]
    return f"=Lists!${col}$2:${col}${n + 1}"


def xl_date(d):
    return (d - EPOCH).days if d else ""


# ---------------------------------------------------------------- formats
class F:
    def __init__(self, wb):
        self.wb = wb
        self._cache = {}

    def __call__(self, **kw):
        key = tuple(sorted(kw.items()))
        if key not in self._cache:
            base = {"font_name": FONT, "font_size": 10, "valign": "top"}
            base.update(kw)
            self._cache[key] = self.wb.add_format(base)
        return self._cache[key]


def lang_label(code: str, lang: str) -> str:
    c = next(x for x in register()["checks"] + register()["conduit_checks"] if x["code"] == code)
    return f"{code} {c['ar'] if lang == 'ar' else c['en']}"


def issues_text(codes, lang):
    return "; ".join(lang_label(c, lang) for c in codes)


# ---------------------------------------------------------------- workbook
def build_workbook(path: Path, reg: dict | None, title_suffix: str = "", shots: dict | None = None) -> dict:
    """Write one workbook. reg=None writes the empty template."""
    blank = reg is None
    reg = reg or {"settings": {}, "assets": [], "zones": [], "conduits": [], "changes": []}
    res = checks.evaluate(reg)
    res["_has_asof"] = not blank
    st = res["settings"]
    st["_asof_set"] = not blank
    lang = st["lang"]
    wb = xlsxwriter.Workbook(str(path), {"strings_to_numbers": False, "strings_to_formulas": False,
                                         "strings_to_urls": False})
    wb.set_properties({"title": "OT asset register", "subject": "OT asset register kit",
                       "author": "ot-asset-register-kit", "company": "", "comments": f"ot-asset-register-kit {VERSION}",
                       "created": dt.datetime(2026, 12, 25)})
    f = F(wb)
    fmt = {
        "title": f(bold=True, font_size=16, font_color=NAVY),
        "sub": f(italic=True, font_color="595959"),
        "subw": f(italic=True, font_color="595959", text_wrap=True),
        "arw": f(italic=True, font_color="595959", text_wrap=True, reading_order=2, align="right"),
        "h": f(bold=True, font_color="FFFFFF", bg_color=NAVY, border=1, text_wrap=True),
        "h2": f(bold=True, bg_color=HEAD2, border=1, text_wrap=True, reading_order=2, align="right"),
        "h2l": f(bold=True, bg_color=HEAD2, border=1, text_wrap=True),
        "in": f(bg_color=INPUT, border=1, text_wrap=True),
        "in_d": f(bg_color=INPUT, border=1, num_format="yyyy-mm-dd"),
        "in_n": f(bg_color=INPUT, border=1, num_format="0.##"),
        "auto": f(bg_color=AUTO, border=1, text_wrap=True),
        "auto_d": f(bg_color=AUTO, border=1, num_format="yyyy-mm-dd"),
        "auto_n": f(bg_color=AUTO, border=1, num_format="0"),
        "auto_p": f(bg_color=AUTO, border=1, num_format="0%", bold=True),
        "txt": f(text_wrap=True),
        "ar": f(text_wrap=True, reading_order=2, align="right"),
        "arb": f(text_wrap=True, reading_order=2, align="right", bold=True),
        "b": f(bold=True),
        "bw": f(bold=True, text_wrap=True),
        "arbw": f(text_wrap=True, reading_order=2, align="right", bold=True),
        "cell": f(border=1, text_wrap=True),
        "cell_ar": f(border=1, text_wrap=True, reading_order=2, align="right"),
        "num": f(border=1, num_format="0"),
        "pct": f(border=1, num_format="0%"),
        "kpi": f(bold=True, font_size=20, font_color=NAVY, align="center", border=1, bg_color="F7F9FC"),
        "kpi_p": f(bold=True, font_size=20, font_color=NAVY, align="center", border=1, bg_color="F7F9FC",
                   num_format="0%"),
        "kpil": f(bold=True, align="center", text_wrap=True, border=1, bg_color=HEAD2),
        "kpil_ar": f(align="center", text_wrap=True, border=1, bg_color=HEAD2, reading_order=2),
        "hidden": f(font_color="808080"),
    }

    sheets = {}
    for name in ["Start", "Assets", "Zones", "Conduits", "Dashboard", "Action list", "OTCC", "Checks",
                 "Asset types", "Purdue model", "Change log", "Import pcap2inventory", "Glossary", "About", "Lists"]:
        sheets[name] = wb.add_worksheet(name)
    for ws in sheets.values():
        ws.set_default_row(15)
        ws.hide_gridlines(2)
    sheets["Start"].activate()
    sheets["Start"].set_tab_color(GREEN)
    for n in ("Assets", "Zones", "Conduits"):
        sheets[n].set_tab_color("BF8F00")
    for n in ("Dashboard", "Action list", "OTCC"):
        sheets[n].set_tab_color(NAVY)

    _lists(wb, sheets["Lists"], f, st, res)
    _start(sheets["Start"], fmt, st)
    _types(sheets["Asset types"], fmt)
    _checks_sheet(sheets["Checks"], fmt, res, lang)
    _assets(wb, sheets["Assets"], fmt, f, reg, res, lang)
    _zones(sheets["Zones"], fmt, reg, res)
    _conduits(sheets["Conduits"], fmt, f, reg, res, lang)
    _dashboard(wb, sheets["Dashboard"], fmt, res, lang)
    _action(sheets["Action list"], fmt, res, lang)
    _otcc(sheets["OTCC"], fmt, res, st)
    _purdue(sheets["Purdue model"], fmt)
    _changes(sheets["Change log"], fmt, reg)
    _import(sheets["Import pcap2inventory"], fmt, f)
    _glossary(sheets["Glossary"], fmt)
    _about(sheets["About"], fmt, title_suffix)
    if shots:  # only for tools/make_images.py: print one area per sheet so each becomes one PDF page
        for name, ws in sheets.items():
            spec = shots.get(name)
            if name == "Lists":
                continue
            ws.print_area(spec["area"] if spec else "A1:B1")
            ws.fit_to_pages(1, 1)
            ws.set_landscape()
            ws.set_margins(0.2, 0.2, 0.2, 0.2)
            ws.hide_gridlines(2)
            for col in (spec or {}).get("hide", []):
                ws.set_column(f"{col}:{col}", None, None, {"hidden": True})
    wb.close()
    return res


def _lists(wb, ws, f, st, res):
    ws.hide()
    for name, col in LIST_COL.items():
        ws.write(f"{col}1", name)
    for name in ["lifecycle", "criticality", "yesno", "yesnona", "support", "remote", "backup", "source", "conduit_path"]:
        for i, item in enumerate(LISTS[name]):
            ws.write(f"{LIST_COL[name]}{i + 2}", item["value"])
    for i, lv in enumerate(register()["levels"]):
        ws.write_number(f"{LIST_COL['levels']}{i + 2}", lv["level"])
    for i, v in enumerate(LANGS):
        ws.write(f"{LIST_COL['language']}{i + 2}", v)
    for i, v in enumerate([1, 2, 3]):
        ws.write_number(f"{LIST_COL['facility']}{i + 2}", v)
    for i, v in enumerate([1, 2, 3, 4]):
        ws.write_number(f"{LIST_COL['sl']}{i + 2}", v)
    for i, (role, typ) in enumerate(p2i.ROLE_TO_TYPE.items()):
        ws.write(f"{LIST_COL['p2i_role']}{i + 2}", role)
        ws.write(f"{LIST_COL['p2i_type']}{i + 2}", typ)
    # settings helpers (named)
    asof = st["asof"]
    has_asof = bool(res.get("_has_asof", True))
    ws.write("Y2", "As-of date used")
    ws.write_formula("Z2", '=IF(Start!$C$8="",TODAY(),Start!$C$8)', None, xl_date(asof) if has_asof else 0)
    ws.write("Y3", "Arabic")
    ws.write_formula("Z3", '=Start!$C$11="العربية"', None, st["lang"] == "ar")
    ws.write("Y4", "Review days")
    ws.write_formula("Z4", "=IF(N(Start!$C$9)>0,Start!$C$9,365)", None, st["review_days"])
    ws.write("Y5", "Backup days")
    ws.write_formula("Z5", "=IF(N(Start!$C$10)>0,Start!$C$10,180)", None, st["backup_days"])
    wb.define_name("AsOf", "=Lists!$Z$2")
    wb.define_name("LangAR", "=Lists!$Z$3")
    wb.define_name("ReviewD", "=Lists!$Z$4")
    wb.define_name("BackupD", "=Lists!$Z$5")
    # totals (used by Dashboard and OTCC)
    t = res["totals"]
    auto = register()["automatic_sources"]
    cnt = {
        "assets": (f"=SUM({A('active')})", t["assets"]),
        "decommissioned": (f'=COUNTIF({A("status")},"Decommissioned")', t["decommissioned"]),
        "with_issues": (f'=COUNTIFS({A("active")},1,{A("issues_n")},">0")', t["with_issues"]),
        "high": (f'=COUNTIFS({A("active")},1,{A("criticality")},"High")', t["high"]),
        "high_with_issues": (f'=COUNTIFS({A("active")},1,{A("criticality")},"High",{A("issues_n")},">0")',
                             t["high_with_issues"]),
        "complete": (f"=COUNTIFS({A('active')},1,{A('f_D1')},0,{A('f_O1')},0,{A('f_C1')},0)",
                     round(t["complete_pct"] * t["assets"])),
        "automatic": ("=" + "+".join(f'COUNTIFS({A("active")},1,{A("source")},"{s}")' for s in auto),
                      round(t["automatic_pct"] * t["assets"])),
        "zones": (f'=COUNTIF({rng("Zones", "A", ZF, ZL)},"?*")', t["zones"]),
        "conduits": (f"=SUM({rng('Conduits', 'N', CF, CL)})", t["conduits"]),
        "conduits_with_issues": (f'=COUNTIFS({rng("Conduits", "N", CF, CL)},1,{rng("Conduits", "K", CF, CL)},">0")',
                                 t["conduits_with_issues"]),
    }
    TOT.clear()
    for i, (k, (formula, val)) in enumerate(cnt.items()):
        r = 10 + i
        ws.write(f"Y{r}", k)
        ws.write_formula(f"Z{r}", formula, None, val)
        TOT[k] = f"Lists!$Z${r}"
    n = t["assets"]
    for i, k in enumerate(["complete", "verified", "owner", "criticality", "automatic"]):
        r = 25 + i
        if k in ("complete", "automatic"):
            num = TOT[k]
        else:
            code = {"verified": "V1", "owner": "O1", "criticality": "C1"}[k]
            num = f"({TOT['assets']}-Checks!$F${CHECK_ROW[code]})"
        ws.write(f"Y{r}", k + "_pct")
        ws.write_formula(f"Z{r}", f"=IF({TOT['assets']}=0,0,{num}/{TOT['assets']})", None,
                         t[f"{k}_pct"] if n else 0)
        TOT[k + "_pct"] = f"Lists!$Z${r}"


TOT: dict[str, str] = {}


def _start(ws, fmt, st):
    ws.fit_to_pages(1, 1)
    ws.set_column("A:A", 2)
    ws.set_column("B:B", 44)
    ws.set_column("C:C", 34)
    ws.set_column("D:D", 39)
    ws.set_column("E:E", 2)
    ws.write("B1", "OT asset register", fmt["title"])
    ws.write("D1", "سجل أصول التقنية التشغيلية (OT)", fmt["arb"])
    ws.write("B2", "Fill the yellow cells. Grey cells fill themselves in.", fmt["sub"])
    ws.write("D2", "عبّئ الخانات الصفراء فقط، والرمادية تتعبّى تلقائياً.", fmt["ar"])
    rows = [
        (4, "Organization", "الجهة", st["organization"], None),
        (5, "Site", "الموقع", st["site"], None),
        (6, "OTCC facility level (1, 2 or 3)", "مستوى المنشأة في OTCC (1 أو 2 أو 3)", st["facility_level"], "facility"),
        (7, "Register owner (role)", "مالك السجل (المسمى الوظيفي)", st["register_owner"], None),
        (8, "As-of date (empty = today)", "تاريخ السجل (فارغ = اليوم)", st["asof"] if st.get("_asof_set", True) else "", "date"),
        (9, "Review period, days (default 365)", "فترة مراجعة الأصل بالأيام (الافتراضي 365)", st["review_days"], "int"),
        (10, "Backup period, days (default 180)", "فترة النسخ الاحتياطي بالأيام (الافتراضي 180)", st["backup_days"], "int"),
        (11, "Language of check results", "لغة نتائج الفحص", LANGS[1] if st["lang"] == "ar" else LANGS[0], "language"),
    ]
    ws.write("B3", "Setting", fmt["h"])
    ws.write("C3", "Your value · قيمتك", fmt["h"])
    ws.write("D3", "الإعداد", fmt["h2"])
    for r, en, ar, val, kind in rows:
        ws.write(f"B{r}", en, fmt["cell"])
        ws.write(f"D{r}", ar, fmt["cell_ar"])
        if kind == "date":
            if val:
                ws.write_number(f"C{r}", xl_date(val), fmt["in_d"])
            else:
                ws.write_blank(f"C{r}", None, fmt["in_d"])
            ws.data_validation(f"C{r}", {"validate": "date", "criteria": ">", "value": dt.date(2000, 1, 1),
                                         "error_message": "Enter a date, e.g. 2026-12-31 / أدخل تاريخاً"})
        elif kind == "int":
            ws.write_number(f"C{r}", val, fmt["in_n"])
            ws.data_validation(f"C{r}", {"validate": "integer", "criteria": "between", "minimum": 1,
                                         "maximum": 3650})
        elif kind in ("facility", "language"):
            if val in (None, ""):
                ws.write_blank(f"C{r}", None, fmt["in"])
            elif isinstance(val, int):
                ws.write_number(f"C{r}", val, fmt["in"])
            else:
                ws.write(f"C{r}", val, fmt["in"])
            ws.data_validation(f"C{r}", {"validate": "list", "source": list_ref(kind)})
        else:
            ws.write(f"C{r}", val or "", fmt["in"])
    r = 13
    ws.write(f"B{r}", "How to use it", fmt["h"])
    ws.write(f"C{r}", "", fmt["h"])
    ws.write(f"D{r}", "طريقة الاستخدام", fmt["h2"])
    steps = [
        ("1. Fill in the settings above.", "1. عبّئ الإعدادات في الأعلى."),
        ("2. Zones: list your network zones and their Purdue levels.", "2. ورقة Zones: اكتب مناطق الشبكة ومستويات Purdue لكل منطقة."),
        ("3. Assets: one row per device. Start with controllers, HMIs, servers and network gear.",
         "3. ورقة Assets: صف لكل جهاز. ابدأ بالمتحكمات والشاشات والخوادم وأجهزة الشبكة."),
        ("4. Conduits: list the connections between zones.", "4. ورقة Conduits: اكتب الاتصالات بين المناطق."),
        ("5. Dashboard and Action list show what to fix first.", "5. ورقتا Dashboard و Action list توضحان وش تصلّح أول."),
        ("6. OTCC shows which controls the register gives evidence for.", "6. ورقة OTCC توضح أي الضوابط يثبتها السجل."),
        ("Have a pcap2inventory capture? Paste it into 'Import pcap2inventory'.",
         "عندك نتيجة pcap2inventory؟ الصقها في ورقة Import pcap2inventory."),
    ]
    for i, (en, ar) in enumerate(steps):
        ws.write(f"B{r + 1 + i}", en, fmt["txt"])
        ws.write(f"D{r + 1 + i}", ar, fmt["ar"])
        ws.set_row(r + i, 30)
    r = r + 2 + len(steps)
    ws.write(f"B{r}", "Criticality", fmt["h"])
    ws.write(f"C{r}", "Meaning", fmt["h"])
    ws.write(f"D{r}", "درجة الحساسية ومعناها", fmt["h2"])
    for i, c in enumerate(LISTS["criticality"]):
        ws.write(f"B{r + 1 + i}", f"{c['value']} · {c['ar']}", fmt["cell"])
        ws.write(f"C{r + 1 + i}", c["en_desc"], fmt["cell"])
        ws.write(f"D{r + 1 + i}", c["ar_desc"], fmt["cell_ar"])
        ws.set_row(r + i, 42)
    r = r + 2 + len(LISTS["criticality"])
    ws.write(f"B{r}", "Colours", fmt["h"])
    ws.write(f"C{r}", "", fmt["h"])
    ws.write(f"D{r}", "الألوان", fmt["h2"])
    ws.write(f"B{r + 1}", "You fill in", fmt["in"])
    ws.write(f"C{r + 1}", "Yellow cells", fmt["cell"])
    ws.write(f"D{r + 1}", "الخانات الصفراء تعبّيها أنت", fmt["cell_ar"])
    ws.write(f"B{r + 2}", "Automatic", fmt["auto"])
    ws.write(f"C{r + 2}", "Grey cells: don't type over them", fmt["cell"])
    ws.write(f"D{r + 2}", "الخانات الرمادية تلقائية، لا تكتب فوقها", fmt["cell_ar"])
    ws.merge_range(f"B{r + 4}:C{r + 4}", "Unofficial. Not affiliated with or endorsed by the NCA. OTCC control names "
                   "are short summaries written for this kit; the official Arabic OTCC document is binding.",
                   fmt["subw"])
    ws.write(f"D{r + 4}", "غير رسمي ولا يتبع الهيئة الوطنية للأمن السيبراني. أسماء الضوابط ملخصات مختصرة، والنص العربي "
                          "الرسمي لـ OTCC هو المرجع.", fmt["ar"])
    ws.set_row(r + 3, 39)


def _types(ws, fmt):
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.set_column("A:A", 26)
    ws.set_column("B:B", 30)
    ws.set_column("C:C", 30)
    ws.set_column("D:G", 10)
    ws.set_column("H:H", 26)
    ws.set_column("I:J", 50)
    ws.write("A1", "Asset types · أنواع الأصول", fmt["title"])
    ws.write("A2", "The values you can pick in the Assets sheet's 'Asset type' column.", fmt["sub"])
    heads = ["Type (pick this)", "Name", "الاسم", "Usual Purdue level", "Needs backup", "Safety system (SIS)",
             "Between zones", "OTCC controls for this type", "What it is", "ما هو"]
    for i, h in enumerate(heads):
        ws.write(3, i, h, fmt["h2"] if h in ("الاسم", "ما هو") else fmt["h"])
    for i, t in enumerate(TYPES):
        r = TF - 1 + i
        yn = lambda b: "Yes" if b else "No"  # noqa: E731
        ws.write(r, 0, t["id"], fmt["cell"])
        ws.write(r, 1, t["en"], fmt["cell"])
        ws.write(r, 2, t["ar"], fmt["cell_ar"])
        if t["level"] is None:
            ws.write(r, 3, "", fmt["cell"])
        else:
            ws.write_number(r, 3, t["level"], fmt["cell"])
        ws.write(r, 4, yn(t["backup"]), fmt["cell"])
        ws.write(r, 5, yn(t["sis"]), fmt["cell"])
        ws.write(r, 6, yn(t["boundary"]), fmt["cell"])
        ws.write(r, 7, ", ".join(t["otcc"]), fmt["cell"])
        ws.write(r, 8, t["desc_en"], fmt["cell"])
        ws.write(r, 9, t["desc_ar"], fmt["cell_ar"])
        ws.set_row(r, 30)
    ws.freeze_panes(4, 1)


def _checks_sheet(ws, fmt, res, lang):
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.set_column("A:A", 7)
    ws.set_column("B:C", 26)
    ws.set_column("D:D", 30)
    ws.set_column("E:E", 16)
    ws.set_column("F:F", 9)
    ws.set_column("G:J", 44)
    ws.write("A1", "Checks · الفحوصات", fmt["title"])
    ws.write("A2", "What each check looks for, why OTCC cares, and how to fix it. Counts update as you fill the register.",
             fmt["sub"])
    heads = ["Code", "Check", "الفحص", "Shown as (language on Start)", "OTCC", "Count", "Rule", "القاعدة", "How to fix",
             "طريقة المعالجة"]

    def block(top, items, src_cols, label):
        for i, h in enumerate(heads):
            ws.write(top - 1, i, label if (i == 1 and label) else h,
                     fmt["h2"] if h in ("الفحص", "القاعدة", "طريقة المعالجة") else fmt["h"])
        for i, c in enumerate(items):
            r = top + i
            ws.write(f"A{r}", c["code"], fmt["cell"])
            ws.write(f"B{r}", c["en"], fmt["cell"])
            ws.write(f"C{r}", c["ar"], fmt["cell_ar"])
            ws.write_formula(f"D{r}", f'=A{r}&" "&IF(LangAR,C{r},B{r})', fmt["auto"], lang_label(c["code"], lang))
            ws.write(f"E{r}", ", ".join(c["otcc"]), fmt["cell"])
            ws.write_formula(f"F{r}", f"=SUM({src_cols(c['code'])})", fmt["auto_n"], res["totals"]["count"][c["code"]])
            ws.write(f"G{r}", c["rule_en"], fmt["cell"])
            ws.write(f"H{r}", c["rule_ar"], fmt["cell_ar"])
            ws.write(f"I{r}", c["fix_en"], fmt["cell"])
            ws.write(f"J{r}", c["fix_ar"], fmt["cell_ar"])
            ws.set_row(r - 1, 45)

    block(5, register()["checks"], lambda code: A(f"f_{code}"), "Asset check")
    kcol = dict(zip(checks.CONDUIT_CHECKS, ["W", "X", "Y", "Z"], strict=True))
    block(23, register()["conduit_checks"], lambda code: rng("Conduits", kcol[code], CF, CL), "Conduit check")
    ws.freeze_panes(4, 1)


def _assets(wb, ws, fmt, f, reg, res, lang):
    ws.write("A1", "Assets · الأصول", fmt["title"])
    ws.write("A2", "One row per device. Yellow = you fill in · Grey = automatic · * = required", fmt["sub"])
    ws.write(f"{L['owner']}2", "صف لكل جهاز. الأصفر تعبّيه أنت، والرمادي تلقائي، والنجمة (*) إلزامي", fmt["sub"])
    for i, c in enumerate(COLS):
        star = " *" if c["need"] == "required" else ""
        ws.write(2, i, c["en"] + star, fmt["h"])
        ws.write(3, i, c["ar"] + star, fmt["h2"])
        width = c.get("width", 14)
        ws.set_column(i, i, width)
        ws.write_comment(2, i, f"{c['help_en']}\n\n{c['help_ar']}", {"x_scale": 2.2, "y_scale": 1.6,
                                                                     "font_name": FONT})
    comp = [("zone_name", "Zone name", "اسم المنطقة", 18), ("otcc", "OTCC controls for this type", "ضوابط OTCC لهذا النوع", 20),
            ("review_due", "Next review due", "موعد المراجعة القادمة", 12), ("issues_n", "Issues", "عدد الملاحظات", 8),
            ("issues", "Check results", "نتائج الفحص", 48)]
    for key, en, ar, w in comp:
        ci = KEYS.__len__() + _extra.index(key)
        ws.write(2, ci, en, fmt["h"])
        ws.write(3, ci, ar, fmt["h2"])
        ws.set_column(ci, ci, w)
    first_hidden = len(KEYS) + _extra.index("active")
    for i, key in enumerate(_extra[_extra.index("active"):]):
        ci = first_hidden + i
        ws.write(2, ci, key, fmt["hidden"])
        ws.set_column(ci, ci, 6, None, {"hidden": True})
    ws.set_row(2, 45)
    ws.set_row(3, 45)
    ws.freeze_panes(4, 2)
    ws.autofilter(3, 0, LAST - 1, len(KEYS) + _extra.index("issues"))

    # data validations (whole column)
    for c in COLS:
        col = L[c["key"]]
        cr = f"{col}{FIRST}:{col}{LAST}"
        msg = {"input_title": c["en"][:32], "input_message": (c["help_en"] + "\n" + c["help_ar"])[:255]}
        lst = c.get("list")
        if lst == "types":
            ws.data_validation(cr, {"validate": "list", "source": f"='Asset types'!$A${TF}:$A${TL}", **msg,
                                    "error_type": "warning",
                                    "error_message": "Pick a type from the list (see Asset types). / اختر من القائمة"})
        elif lst == "zones":
            ws.data_validation(cr, {"validate": "list", "source": f"=Zones!$A${ZF}:$A${ZL}", **msg,
                                    "error_type": "warning",
                                    "error_message": "Add this zone on the Zones sheet first. / أضف المنطقة في ورقة Zones أولاً"})
        elif lst:
            ws.data_validation(cr, {"validate": "list", "source": list_ref(lst), **msg, "error_type": "warning",
                                    "error_message": "Pick a value from the list. / اختر قيمة من القائمة"})
        elif c["kind"] == "date":
            ws.data_validation(cr, {"validate": "date", "criteria": ">", "value": dt.date(1990, 1, 1), **msg,
                                    "error_type": "warning", "error_message": "Enter a date, e.g. 2026-12-31 / أدخل تاريخاً"})
        elif c["kind"] == "number":
            ws.data_validation(cr, {"validate": "decimal", "criteria": ">=", "value": 0, **msg,
                                    "error_type": "warning", "error_message": "Enter a number. / أدخل رقماً"})
        else:
            ws.data_validation(cr, {"validate": "any", **msg})

    assets = reg["assets"]
    rows = res["assets"]
    ab = lambda r, k: f"{L[k]}{r}"  # noqa: E731
    for i in range(ASSET_ROWS):
        r = FIRST + i
        a = assets[i] if i < len(assets) else None
        ev = rows[i] if i < len(rows) else None
        for c in COLS:
            col = L[c["key"]]
            v = a.get(c["key"]) if a else None
            if c["kind"] == "date":
                d = v if isinstance(v, dt.date) else (dt.date.fromisoformat(str(v)) if v else None)
                if d:
                    ws.write_number(f"{col}{r}", xl_date(d), fmt["in_d"])
                else:
                    ws.write_blank(f"{col}{r}", None, fmt["in_d"])
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                ws.write_number(f"{col}{r}", v, fmt["in_n"])
            elif v not in (None, ""):
                ws.write_string(f"{col}{r}", str(v), fmt["in"])
            else:
                ws.write_blank(f"{col}{r}", None, fmt["in"])

        txt = issues_text(ev["codes"], lang) if ev else ""
        ws.set_row(r - 1, 15 if len(txt) <= 50 else (27 if len(txt) <= 100 else 42))

        def W(key, formula, value, fm="auto"):
            ws.write_formula(f"{L[key]}{r}", formula, fmt[fm], value)  # noqa: B023

        act = ab(r, "active")
        zone, typ, lvl = ab(r, "zone"), ab(r, "type"), ab(r, "level")
        zmatch = f"MATCH({zone},Zones!$A${ZF}:$A${ZL},0)"
        tmatch = f"MATCH({typ},'Asset types'!$A${TF}:$A${TL},0)"
        e = ev or {"active": False, "flags": {c: False for c in checks.ASSET_CHECKS}, "zone_found": False,
                   "zone_from": None, "zone_to": None, "zone_sis": False, "type_otcc": "", "review_due": None,
                   "issues": 0, "codes": [], "crit_rank": 4, "asset": {}}
        t = next((x for x in TYPES if a and str(a.get("type") or "").casefold() == x["id"].casefold()), None)
        z = None
        if a and e["zone_found"]:
            z = next(x for x in reg["zones"] if str(x.get("id")).casefold() == str(a["zone"]).casefold())
        W("active", f'=IF(AND(OR({ab(r, "id")}<>"",{ab(r, "name")}<>"",{typ}<>""),{ab(r, "status")}<>"Decommissioned"),1,0)',
          int(e["active"]), "hidden")
        W("zfound", f'=IF({zone}="",0,IF(ISNA({zmatch}),0,1))', int(e["zone_found"]), "hidden")
        zf = e["zone_from"]
        zt = e["zone_to"]
        W("zfrom", f'=IF({ab(r, "zfound")}=1,IF(INDEX(Zones!$C${ZF}:$C${ZL},{zmatch})="","",'
                   f'INDEX(Zones!$C${ZF}:$C${ZL},{zmatch})),"")', zf if zf is not None else "", "hidden")
        W("zto", f'=IF({ab(r, "zfound")}=1,IF(INDEX(Zones!$D${ZF}:$D${ZL},{zmatch})="","",'
                 f'INDEX(Zones!$D${ZF}:$D${ZL},{zmatch})),"")', zt if zt is not None else "", "hidden")
        W("zsis", f'=IF({ab(r, "zfound")}=1,IF(INDEX(Zones!$E${ZF}:$E${ZL},{zmatch})="Yes",1,0),0)',
          int(e["zone_sis"]), "hidden")
        for key, col in (("tbackup", "E"), ("tsis", "F"), ("tboundary", "G")):
            val = int(bool(t and t[{"tbackup": "backup", "tsis": "sis", "tboundary": "boundary"}[key]]))
            W(key, f'=IF({typ}="",0,IFERROR(IF(INDEX(\'Asset types\'!${col}${TF}:${col}${TL},{tmatch})="Yes",1,0),0))',
              val, "hidden")
        fl = e["flags"]
        on = f"{act}=1"
        cond = {
            "D1": f'OR({ab(r, "id")}="",{ab(r, "name")}="",{typ}="",{lvl}="",{zone}="")',
            "D2": f'{ab(r, "id")}<>"",COUNTIF({A("id")},{ab(r, "id")})>1',
            "D3": f'{ab(r, "ip")}<>"",COUNTIF({A("ip")},{ab(r, "ip")})>1',
            "O1": f'{ab(r, "owner")}=""',
            "C1": f'{ab(r, "criticality")}=""',
            "V1": f'OR({ab(r, "verified")}="",{ab(r, "verified")}<AsOf-ReviewD)',
            "S1": f'{ab(r, "support")}="End of support"',
            "P1": f'{ab(r, "passwords")}="No"',
            "R1": f'{ab(r, "remote")}="Direct vendor access"',
            "B1": f'{ab(r, "tbackup")}=1,{ab(r, "backup")}<>"Offline copy",{ab(r, "backup")}<>"N/A"',
            "B2": f'{ab(r, "tbackup")}=1,{ab(r, "backup")}="Offline copy",'
                  f'OR({ab(r, "backup_date")}="",{ab(r, "backup_date")}<AsOf-BackupD)',
            "L1": f'{ab(r, "logs")}="No"',
            "U1": f'N({ab(r, "vulns")})>0',
            "Z2": f'{ab(r, "tsis")}=1,{zone}<>"",{ab(r, "zsis")}=0',
            "Z3": f'{zone}<>"",{ab(r, "zfound")}=0',
        }
        for code in checks.ASSET_CHECKS:
            if code == "Z1":
                formula = (f'=IF(AND({on},ISNUMBER({lvl}),{ab(r, "zfound")}=1,{ab(r, "tboundary")}=0,'
                           f'ISNUMBER({ab(r, "zfrom")}),ISNUMBER({ab(r, "zto")})),'
                           f'IF(OR({lvl}<{ab(r, "zfrom")},{lvl}>{ab(r, "zto")}),1,0),0)')
            else:
                formula = f"=IF(AND({on},{cond[code]}),1,0)"
            W(f"f_{code}", formula, int(fl[code]), "hidden")
        fcols = [ab(r, f"f_{c}") for c in checks.ASSET_CHECKS]
        W("issues_n", f"=SUM({fcols[0]}:{fcols[-1]})", e["issues"], "auto_n")
        parts = "&".join(f'IF({ab(r, "f_" + c)}=1,"; "&Checks!$D${CHECK_ROW[c]},"")' for c in checks.ASSET_CHECKS)
        W("issues", f"=MID({parts},3,2000)", issues_text(e["codes"], lang))
        W("zone_name", f'=IF({ab(r, "zfound")}=1,INDEX(Zones!$B${ZF}:$B${ZL},{zmatch})&"","")',
          (z.get("name") or "") if z else "")
        W("otcc", f'=IF({typ}="","",IFERROR(INDEX(\'Asset types\'!$H${TF}:$H${TL},{tmatch})&"",""))',
          t and ", ".join(t["otcc"]) or "")
        rd = e["review_due"]
        W("review_due", f'=IF(AND({on},ISNUMBER({ab(r, "verified")})),{ab(r, "verified")}+ReviewD,"")',
          xl_date(rd) if (rd and e["active"]) else "", "auto_d")
        key = e["crit_rank"] * 100000 + r if (e["active"] and e["issues"] > 0) else ""
        crit = ab(r, "criticality")
        W("key", f'=IF(AND({on},{ab(r, "issues_n")}>0),IF({crit}="High",1,IF({crit}="Medium",2,'
                 f'IF({crit}="Low",3,4)))*100000+ROW(),"")', key, "hidden")
    # highlight rows with issues and decommissioned rows
    issues_col = L["issues_n"]
    ws.conditional_format(f"{issues_col}{FIRST}:{issues_col}{LAST}",
                          {"type": "cell", "criteria": ">", "value": 0,
                           "format": wb.add_format({"bg_color": "FCE4D6", "font_color": "9C0006", "bold": True})})
    ws.conditional_format(f"A{FIRST}:{L['notes']}{LAST}",
                          {"type": "formula", "criteria": f'=${L["status"]}{FIRST}="Decommissioned"',
                           "format": wb.add_format({"font_color": "A6A6A6", "italic": True})})
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(2, 3)
    # print the filled rows (plus a few empty ones), not all 1000 formatted rows
    ws.print_area(f"A1:{L['issues']}{FIRST - 1 + max(len(assets) + 5, 40)}")


def _zones(ws, fmt, reg, res):
    ws.write("A1", "Zones · المناطق", fmt["title"])
    ws.merge_range("A2:E2", "Group assets that share security needs. A zone usually matches a network segment behind a firewall.",
                   fmt["subw"])
    ws.merge_range("F2:L2", "اجمع الأصول التي لها نفس متطلبات الأمن، والمنطقة غالباً قطاع شبكة خلف جدار حماية.", fmt["arw"])
    ws.set_row(1, 30)
    heads = [("Zone ID *", "رقم المنطقة", 10), ("Name", "الاسم", 24), ("Purdue level from *", "من مستوى", 10),
             ("Purdue level to *", "إلى مستوى", 10), ("SIS zone", "منطقة سلامة", 9), ("Purpose", "الغرض", 40),
             ("Target security level (SL-T, optional)", "مستوى الأمان المستهدف (اختياري)", 17), ("Owner", "المالك", 20),
             ("Notes", "ملاحظات", 24), ("Assets", "عدد الأصول", 8), ("High criticality", "حساسية عالية", 9),
             ("Assets with issues", "أصول عليها ملاحظات", 9)]
    for i, (en, ar, w) in enumerate(heads):
        ws.write(2, i, en, fmt["h"])
        ws.write(3, i, ar, fmt["h2"])
        ws.set_column(i, i, w)
    ws.set_row(2, 45)
    ws.set_row(3, 45)
    ws.freeze_panes(4, 1)
    keys = ["id", "name", "level_from", "level_to", "sis", "purpose", "target_sl", "owner", "notes"]
    zones = reg["zones"]
    for i in range(ZONE_ROWS):
        r = ZF + i
        z = zones[i] if i < len(zones) else {}
        for j, k in enumerate(keys):
            v = z.get(k)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                ws.write_number(r - 1, j, v, fmt["in_n"])
            elif v not in (None, ""):
                ws.write_string(r - 1, j, str(v), fmt["in"])
            else:
                ws.write_blank(r - 1, j, None, fmt["in"])
        zr = res["zones"][i] if i < len(res["zones"]) else {"assets": 0, "high": 0, "with_issues": 0, "zone": {}}
        has = bool(z.get("id"))
        ws.write_formula(r - 1, 9, f'=IF(A{r}="","",COUNTIFS({A("zone")},A{r},{A("active")},1))', fmt["auto_n"],
                         zr["assets"] if has else "")
        ws.write_formula(r - 1, 10, f'=IF(A{r}="","",COUNTIFS({A("zone")},A{r},{A("active")},1,{A("criticality")},"High"))',
                         fmt["auto_n"], zr["high"] if has else "")
        ws.write_formula(r - 1, 11, f'=IF(A{r}="","",COUNTIFS({A("zone")},A{r},{A("active")},1,{A("issues_n")},">0"))',
                         fmt["auto_n"], zr["with_issues"] if has else "")
    ws.data_validation(f"C{ZF}:D{ZL}", {"validate": "list", "source": list_ref("levels")})
    ws.data_validation(f"E{ZF}:E{ZL}", {"validate": "list", "source": list_ref("yesno"),
                                        "input_title": "SIS zone", "input_message":
                                        "Yes if this zone holds safety instrumented systems.\nنعم إذا كانت المنطقة لأنظمة السلامة."})
    ws.data_validation(f"G{ZF}:G{ZL}", {"validate": "list", "source": list_ref("sl")})
    ws.print_area(f"A1:L{ZF - 1 + max(len(zones) + 3, 15)}")
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(2, 3)


def _conduits(ws, fmt, f, reg, res, lang):
    ws.write("A1", "Conduits · الاتصالات بين المناطق", fmt["title"])
    ws.merge_range("A2:E2", "Every allowed connection between two zones, and how it is controlled.", fmt["subw"])
    ws.merge_range("F2:L2", "كل اتصال مسموح بين منطقتين، وكيف يتم التحكم فيه.", fmt["arw"])
    ws.set_row(1, 30)
    heads = [("Conduit ID *", "رقم الاتصال", 9), ("Zone A *", "المنطقة أ", 9), ("Zone B *", "المنطقة ب", 9),
             ("Protocols / ports", "البروتوكولات والمنافذ", 30), ("Purpose", "الغرض", 38),
             ("Path (how it is controlled)", "المسار", 14), ("Remote access", "الوصول عن بعد", 18), ("Notes", "ملاحظات", 26),
             ("Zone A name", "اسم المنطقة أ", 18), ("Zone B name", "اسم المنطقة ب", 18), ("Issues", "عدد الملاحظات", 8),
             ("Check results", "نتائج الفحص", 46)]
    for i, (en, ar, w) in enumerate(heads):
        ws.write(2, i, en, fmt["h"])
        ws.write(3, i, ar, fmt["h2"])
        ws.set_column(i, i, w)
    for col in "MNOPQRSTUVWXYZ":
        ws.set_column(f"{col}:{col}", 5, None, {"hidden": True})
    ws.write("N3", "active", fmt["hidden"])
    ws.set_row(2, 30)
    ws.set_row(3, 30)
    ws.freeze_panes(4, 1)
    keys = ["id", "zone_a", "zone_b", "protocols", "purpose", "path", "remote", "notes"]
    cons = reg["conduits"]
    zones = {str(z["id"]).casefold(): z for z in reg["zones"] if z.get("id")}
    zl = f"Zones!$A${ZF}:$A${ZL}"
    levels = f"Lists!${LIST_COL['levels']}$2:${LIST_COL['levels']}$8"
    for i in range(CONDUIT_ROWS):
        r = CF + i
        c = cons[i] if i < len(cons) else {}
        for j, k in enumerate(keys):
            v = c.get(k)
            if v not in (None, ""):
                ws.write_string(r - 1, j, str(v), fmt["in"])
            else:
                ws.write_blank(r - 1, j, None, fmt["in"])
        cr = res["conduits"][i] if i < len(res["conduits"]) else {"flags": dict.fromkeys(checks.CONDUIT_CHECKS, False),
                                                                    "codes": [], "issues": 0, "active": False}
        za = zones.get(str(c.get("zone_a") or "").casefold())
        zb = zones.get(str(c.get("zone_b") or "").casefold())

        def lv(z, k):
            v = z.get(k) if z else None
            return v if isinstance(v, (int, float)) else ""

        def idx(v):
            return LEVEL_ORDER.index(float(v)) + 1 if v != "" and float(v) in LEVEL_ORDER else ""

        ws.write_formula(f"N{r}", f'=IF(OR(A{r}<>"",B{r}<>"",C{r}<>""),1,0)', fmt["hidden"], int(cr["active"]))
        vals = {"O": lv(za, "level_from"), "P": lv(za, "level_to"), "Q": lv(zb, "level_from"), "R": lv(zb, "level_to")}
        for col, zc, src in (("O", "B", "C"), ("P", "B", "D"), ("Q", "C", "C"), ("R", "C", "D")):
            m = f"MATCH({zc}{r},{zl},0)"
            ws.write_formula(f"{col}{r}", f'=IFERROR(IF(INDEX(Zones!${src}${ZF}:${src}${ZL},{m})="","",'
                                          f'INDEX(Zones!${src}${ZF}:${src}${ZL},{m})),"")', fmt["hidden"], vals[col])
        for col, src in (("S", "O"), ("T", "P"), ("U", "Q"), ("V", "R")):
            ws.write_formula(f"{col}{r}", f'=IF(ISNUMBER({src}{r}),IFERROR(MATCH({src}{r},{levels},0),""),"")',
                             fmt["hidden"], idx(vals[src]))
        fl = cr["flags"]
        ws.write_formula(f"W{r}", f'=IF(AND(N{r}=1,ISNUMBER(S{r}),ISNUMBER(T{r}),ISNUMBER(U{r}),ISNUMBER(V{r})),'
                                  f'IF(AND(MAX(U{r}-T{r},S{r}-V{r})>1,OR(F{r}="",F{r}="None",F{r}="Unknown")),1,0),0)',
                         fmt["hidden"], int(fl["K1"]))
        ws.write_formula(f"X{r}", f'=IF(AND(N{r}=1,G{r}="Direct vendor access"),1,0)', fmt["hidden"], int(fl["K2"]))
        ws.write_formula(f"Y{r}", f'=IF(AND(N{r}=1,E{r}=""),1,0)', fmt["hidden"], int(fl["K3"]))
        ws.write_formula(f"Z{r}", f'=IF(AND(N{r}=1,ISNUMBER(O{r}),ISNUMBER(Q{r})),'
                                  f'IF(OR(AND(O{r}=5,Q{r}<=3),AND(Q{r}=5,O{r}<=3)),1,0),0)', fmt["hidden"], int(fl["K4"]))
        ws.write_formula(f"I{r}", f'=IFERROR(INDEX(Zones!$B${ZF}:$B${ZL},MATCH(B{r},{zl},0))&"","")', fmt["auto"],
                         (za.get("name") or "") if za else "")
        ws.write_formula(f"J{r}", f'=IFERROR(INDEX(Zones!$B${ZF}:$B${ZL},MATCH(C{r},{zl},0))&"","")', fmt["auto"],
                         (zb.get("name") or "") if zb else "")
        ws.write_formula(f"K{r}", f"=SUM(W{r}:Z{r})", fmt["auto_n"], cr["issues"])
        parts = "&".join(f'IF({col}{r}=1,"; "&Checks!$D${CCHECK_ROW[code]},"")'
                         for col, code in zip("WXYZ", checks.CONDUIT_CHECKS, strict=True))
        ws.write_formula(f"L{r}", f"=MID({parts},3,2000)", fmt["auto"], issues_text(cr["codes"], lang))
    ws.data_validation(f"B{CF}:C{CL}", {"validate": "list", "source": f"=Zones!$A${ZF}:$A${ZL}", "error_type": "warning",
                                        "error_message": "Add this zone on the Zones sheet first."})
    ws.data_validation(f"F{CF}:F{CL}", {"validate": "list", "source": list_ref("conduit_path")})
    ws.data_validation(f"G{CF}:G{CL}", {"validate": "list", "source": list_ref("remote")})
    ws.conditional_format(f"K{CF}:K{CL}", {"type": "cell", "criteria": ">", "value": 0,
                                           "format": f(bg_color="FCE4D6", font_color="9C0006", bold=True)})
    ws.print_area(f"A1:L{CF - 1 + max(len(cons) + 3, 15)}")
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(2, 3)


def _dashboard(wb, ws, fmt, res, lang):
    t = res["totals"]
    ws.set_column("A:A", 8)
    ws.set_column("B:B", 30)
    ws.set_column("C:C", 26)
    ws.set_column("D:F", 11)
    ws.set_column("G:G", 3)
    ws.set_column("H:O", 12)
    ws.write("A1", "Dashboard · لوحة النتائج", fmt["title"])
    st = res["settings"]
    ws.write_formula("A2", '=IF(Start!$C$5="","",Start!$C$5&" · ")&"As of "&TEXT(AsOf,"yyyy-mm-dd")',
                     fmt["sub"], ((f"{st['site']} · " if st["site"] else "") + f"As of {st['asof'].isoformat()}")
                     if st.get("_asof_set") else "")
    kpis = [("Assets in register", "أصول في السجل", TOT["assets"], t["assets"], "kpi"),
            ("Assets with issues", "أصول عليها ملاحظات", TOT["with_issues"], t["with_issues"], "kpi"),
            ("High criticality", "حساسية عالية", TOT["high"], t["high"], "kpi"),
            ("High with issues", "عالية وعليها ملاحظات", TOT["high_with_issues"], t["high_with_issues"], "kpi"),
            ("Basic data complete", "اكتمال البيانات الأساسية", TOT["complete_pct"], t["complete_pct"] if t["assets"] else 0, "kpi_p"),
            ("Verified within review period", "تم التحقق خلال فترة المراجعة", TOT["verified_pct"], t["verified_pct"] if t["assets"] else 0, "kpi_p"),
            ("Zones", "المناطق", TOT["zones"], t["zones"], "kpi"),
            ("Conduits with issues", "اتصالات عليها ملاحظات", TOT["conduits_with_issues"], t["conduits_with_issues"], "kpi")]
    # KPI tiles: two rows of four (B..F area uses merged cells)
    tiles = [("B", "B"), ("C", "C"), ("D", "E"), ("F", "F")]
    for i, (en, ar, ref, val, kind) in enumerate(kpis):
        row = 4 if i < 4 else 8
        c1, c2 = tiles[i % 4]
        if c1 == c2:
            ws.write(f"{c1}{row}", en, fmt["kpil"])
            ws.write(f"{c1}{row + 1}", ar, fmt["kpil_ar"])
            ws.write_formula(f"{c1}{row + 2}", f"={ref}", fmt[kind], val)
        else:
            ws.merge_range(f"{c1}{row}:{c2}{row}", en, fmt["kpil"])
            ws.merge_range(f"{c1}{row + 1}:{c2}{row + 1}", ar, fmt["kpil_ar"])
            ws.merge_range(f"{c1}{row + 2}:{c2}{row + 2}", "", fmt[kind])
            ws.write_formula(f"{c1}{row + 2}", f"={ref}", fmt[kind], val)
        ws.set_row(row - 1, 27)
        ws.set_row(row + 1, 33)

    # Purdue table
    r0 = 13
    ws.write(f"A{r0}", "Level", fmt["h"])
    ws.write(f"B{r0}", "Purdue level", fmt["h"])
    ws.write(f"C{r0}", "المستوى", fmt["h2"])
    ws.write(f"D{r0}", "Assets", fmt["h"])
    ws.write(f"E{r0}", "High", fmt["h"])
    ws.write(f"F{r0}", "With issues", fmt["h"])
    active = [x for x in res["assets"] if x["active"]]

    def lv_of(x):
        from kit_data import to_level
        return to_level(x["asset"].get("level"))

    def is_high(x):
        return str(x["asset"].get("criticality") or "").casefold() == "high"

    for i, lv in enumerate(register()["levels"]):
        r = r0 + 1 + i
        ws.write_number(f"A{r}", lv["level"], fmt["cell"])
        ws.write(f"B{r}", lv["en"], fmt["cell"])
        ws.write(f"C{r}", lv["ar"], fmt["cell_ar"])
        mine = [x for x in active if lv_of(x) == lv["level"]]
        ws.write_formula(f"D{r}", f"=COUNTIFS({A('active')},1,{A('level')},A{r})", fmt["num"], len(mine))
        ws.write_formula(f"E{r}", f'=COUNTIFS({A("active")},1,{A("level")},A{r},{A("criticality")},"High")', fmt["num"],
                         sum(1 for x in mine if is_high(x)))
        ws.write_formula(f"F{r}", f'=COUNTIFS({A("active")},1,{A("level")},A{r},{A("issues_n")},">0")', fmt["num"],
                         sum(1 for x in mine if x["issues"] > 0))
    r = r0 + 1 + len(register()["levels"])
    ws.write(f"A{r}", "—", fmt["cell"])
    ws.write(f"B{r}", "No level yet", fmt["cell"])
    ws.write(f"C{r}", "بدون مستوى", fmt["cell_ar"])
    mine = [x for x in active if lv_of(x) is None]
    ws.write_formula(f"D{r}", f'=COUNTIFS({A("active")},1,{A("level")},"")', fmt["num"], len(mine))
    ws.write_formula(f"E{r}", f'=COUNTIFS({A("active")},1,{A("level")},"",{A("criticality")},"High")', fmt["num"],
                     sum(1 for x in mine if is_high(x)))
    ws.write_formula(f"F{r}", f'=COUNTIFS({A("active")},1,{A("level")},"",{A("issues_n")},">0")', fmt["num"],
                     sum(1 for x in mine if x["issues"] > 0))
    purdue_last = r

    # criticality table
    r1 = purdue_last + 2
    ws.write(f"A{r1}", "", fmt["h"])
    ws.write(f"B{r1}", "Criticality", fmt["h"])
    ws.write(f"C{r1}", "درجة الحساسية", fmt["h2"])
    ws.write(f"D{r1}", "Assets", fmt["h"])
    ws.write(f"E{r1}", "", fmt["h"])
    ws.write(f"F{r1}", "With issues", fmt["h"])
    for i, c in enumerate(LISTS["criticality"] + [{"value": "", "ar": "غير محددة"}]):
        r = r1 + 1 + i
        crit = c["value"]
        ws.write(f"A{r}", "", fmt["cell"])
        ws.write(f"B{r}", crit or "Not rated yet", fmt["cell"])
        ws.write(f"C{r}", c["ar"], fmt["cell_ar"])
        crit_ref = f'"{crit}"'
        mine = [x for x in active if str(x["asset"].get("criticality") or "").casefold() == crit.casefold()]
        ws.write_formula(f"D{r}", f"=COUNTIFS({A('active')},1,{A('criticality')},{crit_ref})", fmt["num"], len(mine))
        ws.write(f"E{r}", "", fmt["cell"])
        ws.write_formula(f"F{r}", f'=COUNTIFS({A("active")},1,{A("criticality")},{crit_ref},{A("issues_n")},">0")',
                         fmt["num"], sum(1 for x in mine if x["issues"] > 0))
    crit_last = r1 + 4

    # checks table
    r2 = crit_last + 2
    ws.write(f"A{r2}", "Code", fmt["h"])
    ws.write(f"B{r2}", "Check (language on Start)", fmt["h"])
    ws.write(f"C{r2}", "OTCC", fmt["h"])
    ws.write(f"D{r2}", "Found", fmt["h"])
    ws.write(f"E{r2}", "", fmt["h"])
    ws.write(f"F{r2}", "", fmt["h"])
    allchecks = register()["checks"] + register()["conduit_checks"]
    for i, c in enumerate(allchecks):
        r = r2 + 1 + i
        src = CHECK_ROW.get(c["code"]) or CCHECK_ROW[c["code"]]
        ws.write(f"A{r}", c["code"], fmt["cell"])
        ws.write_formula(f"B{r}", f"=IF(LangAR,Checks!$C${src},Checks!$B${src})", fmt["cell"],
                         c["ar"] if lang == "ar" else c["en"])
        ws.write(f"C{r}", ", ".join(c["otcc"]), fmt["cell"])
        ws.write_formula(f"D{r}", f"=Checks!$F${src}", fmt["num"], t["count"][c["code"]])
        ws.write(f"E{r}", "", fmt["cell"])
        ws.write(f"F{r}", "", fmt["cell"])
    checks_last = r2 + len(allchecks)

    # types table
    r3 = checks_last + 2
    ws.write(f"A{r3}", "", fmt["h"])
    ws.write(f"B{r3}", "Asset type", fmt["h"])
    ws.write(f"C{r3}", "نوع الأصل", fmt["h2"])
    ws.write(f"D{r3}", "Assets", fmt["h"])
    ws.write(f"E{r3}", "High", fmt["h"])
    ws.write(f"F{r3}", "With issues", fmt["h"])
    for i, ty in enumerate(TYPES):
        r = r3 + 1 + i
        mine = [x for x in active if str(x["asset"].get("type") or "").casefold() == ty["id"].casefold()]
        ws.write(f"A{r}", "", fmt["cell"])
        ws.write(f"B{r}", ty["id"], fmt["cell"])
        ws.write(f"C{r}", ty["ar"], fmt["cell_ar"])
        ws.write_formula(f"D{r}", f"=COUNTIFS({A('active')},1,{A('type')},B{r})", fmt["num"], len(mine))
        ws.write_formula(f"E{r}", f'=COUNTIFS({A("active")},1,{A("type")},B{r},{A("criticality")},"High")', fmt["num"],
                         sum(1 for x in mine if is_high(x)))
        ws.write_formula(f"F{r}", f'=COUNTIFS({A("active")},1,{A("type")},B{r},{A("issues_n")},">0")', fmt["num"],
                         sum(1 for x in mine if x["issues"] > 0))

    # charts
    ch = wb.add_chart({"type": "column"})
    ch.add_series({"name": "Assets", "categories": f"=Dashboard!$A${r0 + 1}:$A${purdue_last}",
                   "values": f"=Dashboard!$D${r0 + 1}:$D${purdue_last}", "fill": {"color": "8EA9DB"},
                   "data_labels": {"value": True}})
    ch.add_series({"name": "High criticality", "categories": f"=Dashboard!$A${r0 + 1}:$A${purdue_last}",
                   "values": f"=Dashboard!$E${r0 + 1}:$E${purdue_last}", "fill": {"color": NAVY}})
    ch.set_title({"name": "Assets by Purdue level", "name_font": {"size": 11, "name": FONT}})
    ch.set_x_axis({"name": "Purdue level", "num_font": {"name": FONT}})
    ch.set_y_axis({"major_gridlines": {"visible": True, "line": {"color": "E0E0E0"}}, "num_font": {"name": FONT}})
    ch.set_legend({"position": "bottom"})
    ch.set_size({"width": 620, "height": 300})
    ws.insert_chart("H4", ch)
    ch2 = wb.add_chart({"type": "bar"})
    ch2.add_series({"name": "Found", "categories": f"=Dashboard!$A${r2 + 1}:$A${checks_last}",
                    "values": f"=Dashboard!$D${r2 + 1}:$D${checks_last}", "fill": {"color": "C55A11"},
                    "data_labels": {"value": True}})
    ch2.set_title({"name": "Check results", "name_font": {"size": 11, "name": FONT}})
    ch2.set_y_axis({"reverse": True, "num_font": {"name": FONT}})
    ch2.set_legend({"none": True})
    ch2.set_size({"width": 620, "height": 520})
    ws.insert_chart("H20", ch2)

    # fix first
    rf = 48
    ws.write(f"H{rf}", "Fix first · ابدأ بها أولاً (top 10 from the Action list)", fmt["b"])
    for i, h in enumerate(["Asset ID", "Name", "Criticality", "Check results"]):
        ws.write(rf, 7 + i, h, fmt["h"])
    ws.merge_range(rf, 10, rf, 14, "Check results", fmt["h"])
    for i in range(10):
        r = rf + 2 + i
        act = res["action"][i] if i < len(res["action"]) else None
        a = act["asset"] if act else {}
        ar = 5 + i
        ws.write_formula(f"H{r}", f"='Action list'!B{ar}", fmt["cell"], str(a.get("id") or "") if act else "")
        ws.write_formula(f"I{r}", f"='Action list'!C{ar}", fmt["cell"], str(a.get("name") or "") if act else "")
        ws.write_formula(f"J{r}", f"='Action list'!F{ar}", fmt["cell"], str(a.get("criticality") or "") if act else "")
        ws.merge_range(r - 1, 10, r - 1, 14, "", fmt["cell"])
        ws.write_formula(f"K{r}", f"='Action list'!H{ar}", fmt["cell"], issues_text(act["codes"], lang) if act else "")
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


def _action(ws, fmt, res, lang):
    ws.write("A1", "Action list · قائمة العمل", fmt["title"])
    ws.merge_range("A2:D2", "Every asset with at least one issue, High criticality first. It updates itself: copy it as values "
                   "if you want to add your own tracking columns.", fmt["subw"])
    ws.merge_range("E2:I2", "كل أصل عليه ملاحظة، والأعلى حساسية أولاً. تتحدث تلقائياً، وانسخها كقيم إذا تبي تضيف أعمدة متابعة.",
                   fmt["arw"])
    ws.set_row(1, 45)
    heads = [("#", "#", 5), ("Asset ID", "رقم الأصل", 13), ("Name", "الاسم", 20), ("Asset type", "النوع", 20),
             ("Zone", "المنطقة", 8), ("Criticality", "الحساسية", 10), ("Issues", "العدد", 7),
             ("Check results", "نتائج الفحص", 60), ("Owner", "المالك", 22)]
    for i, (en, ar, w) in enumerate(heads):
        ws.write(2, i, en, fmt["h"])
        ws.write(3, i, ar, fmt["h2"])
        ws.set_column(i, i, w)
    ws.set_column("J:K", 8, None, {"hidden": True})
    ws.freeze_panes(4, 2)
    act = res["action"]
    src = {"B": "id", "C": "name", "D": "type", "E": "zone", "F": "criticality", "G": "issues_n", "H": "issues",
           "I": "owner"}
    for i in range(ASSET_ROWS):
        r = 5 + i
        x = act[i] if i < len(act) else None
        row = (res["assets"].index(x) + FIRST) if x else ""
        key = x["crit_rank"] * 100000 + row if x else ""
        ws.write_formula(f"J{r}", f'=IFERROR(SMALL({A("key")},ROW()-4),"")', fmt["hidden"], key)
        ws.write_formula(f"K{r}", f'=IF(J{r}="","",MOD(J{r},100000))', fmt["hidden"], row)
        ws.write_formula(f"A{r}", f'=IF(K{r}="","",ROW()-4)', fmt["auto_n"], (i + 1) if x else "")
        for col, k in src.items():
            if k == "issues_n":
                val = x["issues"] if x else ""
                formula = f"=IF($K{r}=\"\",\"\",INDEX(Assets!${L[k]}$1:${L[k]}${LAST},$K{r}))"
                ws.write_formula(f"{col}{r}", formula, fmt["auto_n"], val)
            else:
                if k == "issues":
                    val = issues_text(x["codes"], lang) if x else ""
                else:
                    val = checks._s(x["asset"].get(k)) if x else ""
                formula = f"=IF($K{r}=\"\",\"\",INDEX(Assets!${L[k]}$1:${L[k]}${LAST},$K{r})&\"\")"
                ws.write_formula(f"{col}{r}", formula, fmt["auto"], val)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(2, 3)
    ws.print_area(f"A1:I{4 + max(len(act) + 3, 20)}")


def _otcc(ws, fmt, res, st):
    ws.write("A1", "OTCC evidence · أدلة OTCC", fmt["title"])
    ws.merge_range("A2:E2", "OTCC-1:2022 controls this register helps you show. Titles are short unofficial summaries; read the "
                   "official NCA document for the requirement.", fmt["subw"])
    ws.merge_range("F2:I2", "ضوابط OTCC التي يساعدك السجل في إثباتها. العناوين ملخصات غير رسمية، والمرجع هو وثيقة الهيئة الرسمية.",
                   fmt["arw"])
    ws.set_row(1, 30)
    heads = [("Control", "الضابط", 10), ("Summary (unofficial)", "", 40), ("الملخص (غير رسمي)", "", 40),
             ("Facility levels", "المستويات", 9), ("Applies to you", "ينطبق عليك", 9),
             ("How the register helps", "", 46), ("كيف يساعدك السجل", "", 46), ("Indicator", "المؤشر", 10),
             ("Indicator means", "معنى المؤشر", 30)]
    for i, (en, ar, w) in enumerate(heads):
        is_ar = en.startswith(("الملخص", "كيف"))
        ws.write(2, i, en, fmt["h2"] if is_ar else fmt["h"])
        ws.write(3, i, ar, fmt["h2"])
        ws.set_column(i, i, w)
    ws.freeze_panes(4, 1)
    ctl = otcc_controls()
    means = {
        "verified_pct": "% of assets verified within the review period · نسبة الأصول التي تم التحقق منها",
        "automatic_pct": "% of assets from automatic sources · نسبة الأصول من مصادر آلية",
        "owner_pct": "% of assets with an owner · نسبة الأصول التي لها مالك",
        "criticality_pct": "% of assets with a criticality · نسبة الأصول التي لها حساسية",
    }
    fl = st.get("facility_level")
    for i, link in enumerate(register()["otcc_links"]):
        r = 5 + i
        c = ctl[link["id"]]
        lv = ", ".join(str(x) for x in c["levels"])
        ws.write(f"A{r}", link["id"], fmt["cell"])
        ws.write(f"B{r}", c["title"], fmt["cell"])
        ws.write(f"C{r}", c["title_ar"], fmt["cell_ar"])
        ws.write(f"D{r}", lv, fmt["cell"])
        applies = "" if fl in (None, "") else ("Yes" if str(fl) in lv else "No")
        ws.write_formula(f"E{r}", f'=IF(Start!$C$6="","",IF(ISNUMBER(SEARCH(Start!$C$6,D{r})),"Yes","No"))',
                         fmt["auto"], applies)
        ws.write(f"F{r}", link["how_en"], fmt["cell"])
        ws.write(f"G{r}", link["how_ar"], fmt["cell_ar"])
        m = link["measure"]
        if m.endswith("_pct"):
            ws.write_formula(f"H{r}", f"={TOT[m]}", fmt["auto_p"], checks.measure(res, m) if res["totals"]["assets"] else 0)
            ws.write(f"I{r}", means[m], fmt["cell"])
        elif m.startswith("count_"):
            codes = m[len("count_"):].split("_")
            refs = "+".join(f"Checks!$F${CHECK_ROW.get(c_) or CCHECK_ROW[c_]}" for c_ in codes)
            ws.write_formula(f"H{r}", f"={refs}", fmt["auto_n"], checks.measure(res, m))
            ws.write(f"I{r}", f"Items found by {' + '.join(codes)} (0 is good) · عدد الملاحظات (صفر أفضل)", fmt["cell"])
        else:
            ws.write(f"H{r}", "—", fmt["auto"])
            ws.write(f"I{r}", "No automatic indicator; keep your own evidence · لا يوجد مؤشر تلقائي", fmt["cell"])
        ws.set_row(r - 1, 48)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


def _purdue(ws, fmt):
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.set_column("A:A", 8)
    ws.set_column("B:C", 27)
    ws.set_column("D:E", 48)
    ws.set_column("F:F", 34)
    ws.write("A1", "Purdue model · نموذج Purdue", fmt["title"])
    ws.write("A2", "Use it to give every asset a level. Traffic should only step from one level to the next, "
                   "and IT should meet OT only in the DMZ.", fmt["sub"])
    for i, h in enumerate(["Level", "Name", "الاسم", "What sits here", "ماذا يوجد هنا", "Typical asset types"]):
        ws.write(3, i, h, fmt["h2"] if h in ("الاسم", "ماذا يوجد هنا") else fmt["h"])
    for i, lv in enumerate(reversed(register()["levels"])):
        r = 4 + i
        ws.write_number(r, 0, lv["level"], fmt["cell"])
        ws.write(r, 1, lv["en"], fmt["cell"])
        ws.write(r, 2, lv["ar"], fmt["cell_ar"])
        ws.write(r, 3, lv["desc_en"], fmt["cell"])
        ws.write(r, 4, lv["desc_ar"], fmt["cell_ar"])
        typ = ", ".join(t["id"] for t in TYPES if t["level"] == lv["level"])
        ws.write(r, 5, typ, fmt["cell"])
        ws.set_row(r, 36)
    img = ROOT / "docs" / "images" / "purdue-model.png"
    if img.exists():
        ws.insert_image("B14", str(img), {"x_scale": 0.6, "y_scale": 0.6, "object_position": 3})


def _changes(ws, fmt, reg):
    ws.write("A1", "Change log · سجل التغييرات", fmt["title"])
    ws.write("A2", "Record every change to the register: new assets, moves, retirements, approvals of criticality.",
             fmt["sub"])
    heads = [("Date", "التاريخ", 12), ("Asset ID", "رقم الأصل", 14), ("What changed", "ما الذي تغيّر", 44),
             ("Why / change request", "السبب أو رقم طلب التغيير", 22), ("By (role)", "بواسطة", 22),
             ("Approved by (role)", "اعتمده", 22)]
    for i, (en, ar, w) in enumerate(heads):
        ws.write(2, i, en, fmt["h"])
        ws.write(3, i, ar, fmt["h2"])
        ws.set_column(i, i, w)
    ws.freeze_panes(4, 0)
    keys = ["date", "asset", "change", "why", "by", "approved"]
    ch = reg.get("changes") or []
    ws.print_area(f"A1:F{4 + max(len(ch) + 5, 30)}")
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    for i in range(CHANGE_ROWS):
        c = ch[i] if i < len(ch) else {}
        for j, k in enumerate(keys):
            v = c.get(k)
            if k == "date":
                if v:
                    ws.write_number(4 + i, j, xl_date(v if isinstance(v, dt.date) else dt.date.fromisoformat(str(v))),
                                    fmt["in_d"])
                else:
                    ws.write_blank(4 + i, j, None, fmt["in_d"])
            elif v:
                ws.write_string(4 + i, j, str(v), fmt["in"])
            else:
                ws.write_blank(4 + i, j, None, fmt["in"])


def _import(ws, fmt, f):
    ws.write("A1", "Import pcap2inventory · استيراد من pcap2inventory", fmt["title"])
    ws.merge_range("A2:N2", "1) Open assets.csv from pcap2inventory. 2) Select all and copy. 3) Click cell A6 here and paste. "
                   "4) Copy the yellow-headed block starting at AC7 and use Paste special > Values on the Assets sheet. "
                   "5) Review every row: the tool guesses type, level and zone from network traffic.", fmt["subw"])
    ws.merge_range("A3:N3", "1) افتح ملف assets.csv من pcap2inventory. 2) حدد الكل وانسخ. 3) اضغط الخانة A6 هنا والصق. "
                   "4) انسخ الجدول الذي يبدأ من AC7 والصقه كقيم فقط (Paste special > Values) في ورقة Assets. "
                   "5) راجع كل صف، لأن الأداة تخمّن النوع والمستوى والمنطقة من حركة الشبكة.", fmt["arw"])
    ws.set_row(1, 45)
    ws.set_row(2, 45)
    ws.write("A5", "Paste assets.csv here (header row in row 6) ↓", fmt["b"])
    ws.print_area("A1:N5")
    ws.set_landscape()
    ws.fit_to_pages(1, 1)
    ws.write("AC5", "Ready for the Assets sheet ↓ (copy from row 7, paste as values)", fmt["b"])
    ws.set_column("A:Z", 10)
    off = 28  # AC
    for i, c in enumerate(COLS):
        ws.write(5, off + i, c["en"], f(bold=True, bg_color=INPUT, border=1, text_wrap=True))
        ws.set_column(off + i, off + i, max(10, c.get("width", 12) - 2))
    ws.set_row(5, 30)
    raw = "$A{r}:$Z{r}"
    head = "$A$6:$Z$6"

    def g(field, r):
        return f'IFERROR(INDEX({raw.format(r=r)},MATCH("{field}",{head},0))&"","")'

    roles = f"Lists!${LIST_COL['p2i_role']}$2:${LIST_COL['p2i_role']}${len(p2i.ROLE_TO_TYPE) + 1}"
    types_col = f"Lists!${LIST_COL['p2i_type']}$2:${LIST_COL['p2i_type']}${len(p2i.ROLE_TO_TYPE) + 1}"
    for i in range(ASSET_ROWS):
        r = 7 + i
        blank = f'{g("id", r)}=""'
        fm = {
            "id": f'={g("id", r)}',
            "name": f'=IF({blank},"",IF({g("name", r)}<>"",{g("name", r)},{g("ip", r)}))',
            "type": f'=IF({blank},"",IFERROR(INDEX({types_col},MATCH({g("suggested_role", r)},{roles},0)),"Other"))',
            "vendor": f'={g("mac_vendor", r)}',
            "ip": f'={g("ip", r)}',
            "mac": f'={g("mac", r)}',
            "protocols": f'=IF({g("protocols_served", r)}<>"",{g("protocols_served", r)},{g("protocols_used", r)})',
            "level": f'=IF({g("level", r)}="","",IFERROR(VALUE({g("level", r)}),""))',
            "zone": f'=IF({g("suggested_zone", r)}="","",LEFT({g("suggested_zone", r)},'
                    f'FIND(" ",{g("suggested_zone", r)}&" ")-1))',
            "source": f'=IF({blank},"","pcap2inventory")',
            "verified": f'=IF({g("last_seen", r)}="","",IFERROR(DATEVALUE(LEFT({g("last_seen", r)},10)),""))',
            "notes": f'=IF({blank},"","pcap2inventory: "&{g("suggested_role", r)}&" ("&{g("confidence", r)}&'
                     f'" confidence). "&{g("role_meaning", r)})',
        }
        for j, c in enumerate(COLS):
            if c["key"] in fm:
                style = f(num_format="yyyy-mm-dd") if c["key"] == "verified" else None
                ws.write_formula(r - 1, off + j, fm[c["key"]], style, "")


def _glossary(ws, fmt):
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.set_column("A:A", 30)
    ws.set_column("B:B", 30)
    ws.set_column("C:D", 60)
    ws.write("A1", "Glossary · قاموس المصطلحات", fmt["title"])
    for i, h in enumerate(["Term", "المصطلح", "Meaning", "المعنى"]):
        ws.write(2, i, h, fmt["h2"] if i in (1, 3) else fmt["h"])
    for i, t in enumerate(glossary()):
        ws.write(3 + i, 0, t["term"], fmt["cell"])
        ws.write(3 + i, 1, t["ar"], fmt["cell_ar"])
        ws.write(3 + i, 2, t["en"], fmt["cell"])
        ws.write(3 + i, 3, t["ar_desc"], fmt["cell_ar"])
        ws.set_row(3 + i, 33)


def _about(ws, fmt, suffix):
    ws.set_column("A:A", 72)
    lines = [
        ("OT asset register kit " + VERSION, "title"),
        (suffix.strip(" ·") or "Empty template", "sub"),
        ("https://github.com/abbashuss95/ot-asset-register-kit", "txt"),
        ("", "txt"),
        ("An Excel template for an OT/ICS asset register: Purdue levels, zones and conduits, criticality, and checks "
         "linked to the Saudi NCA OTCC-1:2022 controls. Works in Excel, LibreOffice and Google Sheets.", "txt"),
        ("قالب Excel لسجل أصول أنظمة التحكم الصناعي: مستويات Purdue والمناطق والاتصالات ودرجة الحساسية، مع فحوصات "
         "مربوطة بضوابط OTCC-1:2022 من الهيئة الوطنية للأمن السيبراني.", "ar"),
        ("", "txt"),
        ("Unofficial. Not affiliated with or endorsed by the NCA. OTCC control IDs follow the NCA documents; the titles "
         "are short summaries written for this kit, not the official text. The official Arabic OTCC document is binding.",
         "txt"),
        ("غير رسمي ولا يتبع الهيئة الوطنية للأمن السيبراني. أرقام الضوابط حسب وثائق الهيئة، والعناوين ملخصات مختصرة "
         "وليست النص الرسمي. النص العربي الرسمي لـ OTCC هو المرجع.", "ar"),
        ("", "txt"),
        ("Code: MIT. Data, texts and template: CC BY 4.0 (attribution: \"ot-asset-register-kit by Abbas Alhamed\").",
         "txt"),
        ("OTCC summaries come from the otcc-mapping project (CC BY 4.0). Example sites are fictional.", "txt"),
        ("Keep your filled register in a protected place: it describes how your site could be attacked (OTCC 2-1-1-3).",
         "bw"),
        ("احفظ السجل بعد تعبئته في مكان محمي، لأنه يصف كيف ممكن تُهاجم منشأتك (OTCC 2-1-1-3).", "arbw"),
    ]
    # No fit-to-page scaling here: at 100% the 72-character column leaves several
    # centimetres of paper on the right, so no font can push the text off the page.
    ws.set_portrait()
    ws.set_paper(9)
    ws.print_area(f"A1:A{len(lines)}")
    for i, (text, style) in enumerate(lines):
        ws.write(i, 0, text, fmt[style])
        if style in ("txt", "ar", "bw", "arbw") and len(text) > 70:
            ws.set_row(i, 15 * (len(text) // 70 + 1))


# ---------------------------------------------------------------- CSV + web data
def register_csv(reg: dict) -> str:
    """The Assets sheet as CSV (UTF-8 with BOM so Excel shows Arabic), one row per asset."""
    out = io.StringIO()
    w = csv.writer(out, lineterminator="\r\n")
    w.writerow([c["en"] for c in COLS])
    for a in reg["assets"]:
        row = []
        for c in COLS:
            v = a.get(c["key"])
            if v is None:
                v = ""
            elif isinstance(v, float) and v.is_integer():
                v = int(v)
            v = str(v)
            if v[:1] in ("=", "+", "-", "@") and c["key"] not in ("level", "vulns"):
                v = "'" + v
            row.append(v)
        w.writerow(row)
    return "\ufeff" + out.getvalue()


def web_data() -> dict:
    reg = register()
    ctl = otcc_controls()
    used = sorted({x for c in reg["checks"] + reg["conduit_checks"] for x in c["otcc"]}
                  | {x["id"] for x in reg["otcc_links"]} | {x for t in TYPES for x in t["otcc"]},
                  key=lambda s: [int(p) for p in s.split("-")])
    return {
        "version": VERSION,
        "columns": reg["columns"],
        "lists": reg["lists"],
        "levels": reg["levels"],
        "checks": reg["checks"],
        "conduit_checks": reg["conduit_checks"],
        "otcc_links": reg["otcc_links"],
        "automatic_sources": reg["automatic_sources"],
        "types": TYPES,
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
def outputs(tmp: Path) -> dict[str, Path]:
    """Build every generated file into tmp; returns {relative path: built file}."""
    out = {}
    tmp.mkdir(parents=True, exist_ok=True)
    p = tmp / "ot-asset-register.xlsx"
    build_workbook(p, None)
    out["kit/ot-asset-register.xlsx"] = p
    p = tmp / "ot-asset-register.html"
    p.write_text(build_html(), encoding="utf-8")
    out["kit/ot-asset-register.html"] = p
    p = tmp / "ot-asset-register-template.csv"
    p.write_text(register_csv({"assets": []}), encoding="utf-8")
    out["kit/ot-asset-register-template.csv"] = p
    for name in EXAMPLE_NAMES:
        reg = example(name)
        p = tmp / f"{name}.xlsx"
        build_workbook(p, reg, f" · example: {name} (fictional)")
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
