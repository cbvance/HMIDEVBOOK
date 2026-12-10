#!/usr/bin/env python3
"""
HMIDEVBOOK - HMI Build Workbook generator.

Point it at a project folder that holds:
  - one or more Studio 5000 exports (*.L5X)
  - the IO list (xlsx with an "Instrument Tag" column)
  - the cause and effect matrix (xlsx with a "FIELD DEVICE" column)
  - the P&ID set (pdf, optional; text layer or Tesseract OCR)

It writes into <folder>/hmi_build/:
  - <project>_HMI_Build_Workbook.xlsx
  - <project>_ignition_tags.json   (tag import: one folder per screen)
  - screen_plan.xlsx               (edit this, run again)

No network is used. A gateway backup is read only for the upgrade workbook.

The log of every run is also written to <folder>/hmi_build/hmidevbook.log.

Usage:
  python hmidevbook.py                 opens the window
  python hmidevbook.py <folder>        builds without the window
  python hmidevbook.py <folder> --no-ocr
  python hmidevbook.py <folder> --upgrade   upgrade / modification workbook:
                                           the folder also holds a gateway
                                           backup (.gwbk), which is compared
                                           with the documents
  python hmidevbook.py --version
"""
import collections
import difflib
import fnmatch
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import warnings
import xml.etree.ElementTree as ET

APP = "HMIDEVBOOK"
VERSION = "1.2.1"         # the one place the version is kept
LOG_NAME = "hmidevbook.log"

DEFAULT_CONFIG = {
    # PLC data type -> Ignition UDT type id. A device is any controller tag
    # whose data type is listed here.
    "udt_map": {
        "AI": "AI", "AO": "AO", "AO_Bias": "AO", "DI": "DI", "DOut": "DO",
        "PIDi": "PIDi", "MTR": "MTR", "MTR_E300": "MTR E300",
        "VFD_753": "VFD_753", "Trip_16": "Trip_16", "Vlv": "Vlv",
        "FireDetec": "FireDetect",
    },
    # PLC data type -> module UDT (shown on the controller IO screen)
    "module_map": {
        "AI_MOD_8": "Modules/AI_MOD_8", "AO_MOD_8": "Modules/AO_MOD_8",
        "DI_MOD_16": "Modules/DI_MOD_16", "DO_MOD_16": "Modules/DO_MOD_16",
        "RTD_MOD_4": "Modules/RTD_MOD_4",
    },
    # Tags whose names match any of these are left out (test and help tags).
    "ignore_tags": [r"^Help_", r"^(AI|AO|DI|DO|MTR|MTR_E300|PIDi|Trip_16|Vlv|VFD)_\d\d$"],
    # Controller name -> topic. Blank means: text after the last underscore.
    "topics": {},
    # How a P&ID sheet number looks in any of the documents.
    "pid_regex": r"PD-?\s?(\d{3}[A-Z]?)",
    "pid_prefix": "PD",
    # Instrument prefixes treated as the same point.
    "aliases": {"PIT": "PT", "TT": "TE", "TIT": "TE", "LIT": "LT", "FIT": "FT",
                "PDIT": "PDT", "AIT": "AT", "AE": "AT"},
    "equipment_types": {
        "P": "Pump", "V": "Vessel", "TK": "Storage Tank", "E": "Exchanger",
        "AC": "Air Cooler", "AG": "Auger", "CV": "Conveyor", "C": "Compressor",
        "F": "Filter", "HT": "Heater", "T": "Tower", "MX": "Mixer",
        "CT": "Centrifuge", "DY": "Dryer", "CR": "Crusher", "FL": "Flare",
        "BL": "Blower", "Z": "Package", "PKG": "Package", "VC": "Vapor Combustor",
        "ED": "Expansion Tank", "CP": "Pump Package", "PK": "Package", "LD": "Loading System",
    },
    "standard_screens": ["Main Menu", "IO Networks", "Trend", "Alarms"],
    "ocr_dpi": 200,
    # true: leave out device tags whose PLC description is just "Spare".
    "ignore_spare_descriptions": False,

    # ---- schema: how this job's documents are laid out ---------------------
    # Everything below can be changed per job in hmi_build/hmibuild_config.json.
    # See "A job with different documents" in USER-GUIDE.txt.

    # A bare sheet number with no drawing prefix, as C&E matrices write it.
    "pid_bare_regex": r"^(\d{3}[A-Z]?)\b",
    # The whole drawing number as printed on the P&ID sheets; group 1 is the
    # sheet number. Blank means: letters/digits, dash, 1-4 letters, pid_regex.
    "pid_drawing_regex": "",
    # PLC structure members that hold the range and the four limits. The first
    # name found in a tag is used.
    "limit_members": {"EUMin": ["EUMin"], "EUMax": ["EUMax"],
                      "LLLimit": ["LLLimit", "LimitLL"], "LLimit": ["LLimit", "LimitL"],
                      "HLimit": ["HLimit", "LimitH"], "HHLimit": ["HHLimit", "LimitHH"]},
    # A trip tag is named for what it trips plus this suffix (P5101_Trip1 -> P5101).
    "trip_suffix": r"_Trip\d+$",
    # What each Ignition UDT is, for the sheets that treat kinds differently.
    "udt_roles": {"analog": ["AI"], "pid": ["PIDi"], "motor": ["MTR", "MTR E300", "VFD_753"],
                  "valve": ["Vlv"], "output": ["DO"], "trip": ["Trip_16"]},
    # Column and sort order of UDTs. Others follow in name order.
    # Used only when the folder has no L5X: the UDT given to an IO list point,
    # by its signal type. AI also takes RTD and thermocouple points.
    "io_udt": {"AI": "AI", "AO": "AO", "DI": "DI", "DO": "DO"},
    "udt_order": ["MTR", "MTR E300", "VFD_753", "Vlv", "PIDi", "AO", "AI", "DI", "DO",
                  "Trip_16", "FireDetect"],
    # IO list layouts, tried in order. A sheet is an IO list when one row in its
    # first 15 holds a "tag" heading and a "pid" heading of the same layout.
    # "sheets": [] reads the one best sheet; name sheets to read several, or set
    # "all_sheets": true to read every sheet that has the heading row.
    # "range" is a single cell such as "0-1500 PSIG", used when there are no
    # separate EU Min / EU Max columns.
    "io_layouts": [
        {"name": "instrument-tag", "sheets": [],
         "columns": {"tag": ["INSTRUMENT TAG"], "desc": ["DESCRIPTION"], "pid": ["P&ID", "P&ID NO", "PID"],
                     "equip": ["EQUIPMENT"], "system": ["CONTROL SYSTEM", "SYSTEM"],
                     "iotype": ["I/O TYPE", "IO TYPE"], "rectype": ["RECORD TYPE"],
                     "status": ["ASSIGNMENT STATUS"], "addr": ["PLC ADDRESS / INTERFACE", "PLC ADDRESS"],
                     "eumin": ["EU MIN"], "eumax": ["EU MAX"], "units": ["EU UNITS", "UNITS"], "range": [],
                     "ll": ["LL"], "l": ["L"], "h": ["H"], "hh": ["HH"], "loc": ["LOCATION"],
                     "notes": ["NOTES"]}},
        {"name": "tag-drawing", "sheets": [], "all_sheets": True,
         "columns": {"tag": ["TAG"], "desc": ["DESCRIPTION"], "pid": ["DRAWING NAME", "DRAWING", "DRAWING NO"],
                     "equip": ["EQUIPMENT"], "system": ["SYSTEM"], "iotype": ["SIGNAL TYPE"],
                     "rectype": ["FUNCTION"], "status": [], "addr": [],
                     "eumin": [], "eumax": [], "units": [], "range": ["RANGE"],
                     "ll": ["LO LO ALARM"], "l": ["LO ALARM"], "h": ["HI ALARM"], "hh": ["HI HI ALARM"],
                     "loc": ["AREA"], "notes": ["REVISION COMMENT"]}},
    ],
    # C&E layouts, tried in order. A sheet is a C&E when one row in its first 20
    # holds a "device" heading. That row is the header row.
    #   header_also: headings that must be in that row too, when the "device"
    #       heading also appears elsewhere on the sheet
    #   criterion, setpoint, description, timer, pid, system: cause columns,
    #       named in the header row
    #   above: cause columns whose heading sits 1-3 rows above the header row
    #   first_effect_after: heading of the last column before the effects
    #       (blank: effects start after the last cause column)
    #   effect_rows: where each effect column keeps its tag, P&ID, system and
    #       description, counted in rows from the header row (0 = header row,
    #       -2 = two rows above)
    "ce_layouts": [
        {"name": "field-device", "sheets": [], "device": ["FIELD DEVICE"], "header_also": [],
         "criterion": ["CRITERION"], "setpoint": [], "description": ["DESCRIPTION"],
         "timer": [], "pid": [], "system": [],
         "above": {"timer": ["TIMER"], "pid": ["P&ID"], "system": ["SYSTEM"]},
         "first_effect_after": [],
         "effect_rows": {"tag": 0, "system": -1, "pid": -2, "desc": -3}},
        {"name": "tag-number", "sheets": [], "device": ["TAG #", "TAG NO", "TAG NO."], "header_also": ["CONDITION"],
         "criterion": ["CONDITION"], "setpoint": ["SETPOINT"], "description": ["DESCRIPTION"],
         "timer": ["TIMER", "DELAY"], "pid": ["PID", "P&ID"], "system": ["SYSTEM"],
         "above": {},
         "first_effect_after": ["ITEM #", "ITEM"],
         "effect_rows": {"tag": -2, "desc": -3, "pid": -4}},
    ],
}


# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------
def key(s):
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def clean(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def num(v):
    try:
        if v is None or v == "":
            return None
        return float(v)
    except (TypeError, ValueError):
        return None


def numq(v):
    """A number, or the number a cell starts with: '1050 PSIG' -> 1050.0"""
    n = num(v)
    if n is None and isinstance(v, str):
        m = re.match(r"\s*([-+]?\d+(?:\.\d+)?)(?![\d.])", v)
        n = float(m.group(1)) if m else None
    return n


def parse_range(v):
    """'0-1500 PSIG' / '-20 to 130 °F' -> (0.0, 1500.0, 'PSIG')"""
    m = re.match(r"\s*([-+]?\d+(?:\.\d+)?)\s*(?:-|–|TO|/)\s*([-+]?\d+(?:\.\d+)?)\s*(.*)$", clean(v), re.I)
    return (float(m.group(1)), float(m.group(2)), m.group(3).strip()) if m else (None, None, "")


def names(v):
    """A heading setting (one name or a list) -> list of upper case names."""
    if not v:
        return []
    return [clean(x).upper() for x in ([v] if isinstance(v, str) else v)]


def col_of(hdr, v):
    """Index of the first of these headings in the header row, or None."""
    for n in names(v):
        if n in hdr:
            return hdr.index(n)
    return None


def say_console(s):
    """print, but never fail: a windowed exe has no console at all."""
    try:
        print(s, flush=True)
    except Exception:
        pass


class Log:
    def __init__(self, sink=None):
        self.sink = sink or say_console
        self.lines = []

    def __call__(self, s):
        self.lines.append(s)
        self.sink(s)


def split_tag(k):
    """FIC1270B1 -> ('FIC', '1270', 'B1')"""
    m = re.match(r"^([A-Z]+?)(\d{2,4})([A-Z]\d?)?$", k)
    return m.groups(default="") if m else None


def expand_tags(text):
    """One messy cell -> list of tag keys.
    'XA-5125 & XA-5126', 'XY-5120 A-D', 'TE - 5340E/F', 'XC-5000 (SOV-5000)',
    'P-7020/21', 'C-5630 A/B'."""
    out = []
    text = str(text or "").upper()
    parts = re.split(r"[&,;\n()]|\bAND\b", text)
    for p in parts:
        p = p.strip()
        if not p or "FUTURE" in p:
            continue
        m = re.match(r"^([A-Z]{1,5})\s*[-_ ]?\s*(\d{2,4})\s*(.*)$", p)
        if not m:
            continue
        pre, n, rest = m.group(1), m.group(2), re.sub(r"\s+", "", m.group(3))
        rest = rest.replace("-", "~") if re.fullmatch(r"[A-Z]-[A-Z]", rest) else rest
        if rest == "":
            out.append(pre + n)
        elif re.fullmatch(r"[A-Z]\d?", rest):
            out.append(pre + n + rest)
        elif re.fullmatch(r"[A-Z]~[A-Z]", rest):
            for c in range(ord(rest[0]), ord(rest[2]) + 1):
                out.append(pre + n + chr(c))
            out.append(pre + n)
        elif re.fullmatch(r"[A-Z](/[A-Z])+", rest):
            for c in rest.split("/"):
                out.append(pre + n + c)
            out.append(pre + n)
        elif re.fullmatch(r"(/\d{1,4}[A-Z]?)+", rest):
            out.append(pre + n)
            for c in rest.strip("/").split("/"):
                d = re.match(r"\d+", c).group(0)
                out.append(pre + n[: len(n) - len(d)] + c if len(d) < len(n) else pre + c)
        elif re.fullmatch(r"[A-Z]\d?/.*", rest):
            out.append(pre + n + rest.split("/")[0])
        else:
            out.append(pre + n)
    seen, res = set(), []
    for o in out:
        if o not in seen:
            seen.add(o)
            res.append(o)
    return res


# --------------------------------------------------------------------------
# readers
# --------------------------------------------------------------------------
def read_l5x(path, cfg, log):
    """Controller-scope tags with data type, description and limits."""
    tags, stack, ctrl = [], [], None
    member = {}                         # PLC member name -> the name used in here
    for canon_name, plc_names in cfg["limit_members"].items():
        for i, n in enumerate([plc_names] if isinstance(plc_names, str) else plc_names):
            member.setdefault(n, (canon_name, i))
    cur = None
    for ev, el in ET.iterparse(path, events=("start", "end")):
        if ev == "start":
            stack.append(el.tag)
            if el.tag == "Controller" and ctrl is None:
                ctrl = el.get("Name")
            if el.tag == "Tag" and stack[-3:-1] == ["Controller", "Tags"]:
                cur = el
            continue
        stack.pop()
        if el is cur:
            d = el.find("Description")
            t = {"name": el.get("Name"), "dt": el.get("DataType") or "",
                 "desc": (d.text or "").strip() if d is not None else ""}
            rank = {}
            for m in el.iter("DataValueMember"):
                hit = member.get(m.get("Name"))
                if hit and hit[1] < rank.get(hit[0], 99):
                    rank[hit[0]] = hit[1]
                    t[hit[0]] = num(m.get("Value"))
            tags.append(t)
            cur = None
            el.clear()
        elif cur is None and el.tag in ("Program", "AddOnInstructionDefinition", "Module", "DataType"):
            el.clear()
    topic = cfg["topics"].get(ctrl) or (ctrl or "PLC").split("_")[-1]
    log(f"  {os.path.basename(path)}: controller {ctrl}, topic [{topic}], {len(tags)} controller tags")
    return {"controller": ctrl, "topic": topic, "tags": tags, "file": os.path.basename(path)}


def _sheet_rows(ws, limit=None):
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if limit and i >= limit:
            break
        yield list(r)


def io_header(rows, lay):
    """Row index of this layout's header row in the first 15 rows, or None."""
    c = lay.get("columns", {})
    for i, r in enumerate(rows[:15]):
        cells = [clean(x).upper() for x in r if x is not None]
        if any(n in cells for n in names(c.get("tag"))) and any(n in cells for n in names(c.get("pid"))):
            return i
    return None


def ce_header(rows, lay):
    for i, r in enumerate(rows[:20]):
        cells = [clean(x).upper() for x in r if x is not None]
        if any(n in cells for n in names(lay.get("device"))) and all(n in cells for n in names(lay.get("header_also"))):
            return i
    return None


def _wanted(lay, title):
    return not lay.get("sheets") or clean(title).upper() in names(lay["sheets"])


def classify_xlsx(path, cfg=None):
    """-> ('io' | 'ce' | None, sheet name)"""
    import openpyxl
    cfg = cfg or DEFAULT_CONFIG
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None, None
    best = (None, None, 0)
    try:
        for ws in wb.worksheets:
            rows = list(_sheet_rows(ws, 20))
            if any(_wanted(lay, ws.title) and ce_header(rows, lay) is not None for lay in cfg["ce_layouts"]):
                return "ce", ws.title
            if any(_wanted(lay, ws.title) and io_header(rows, lay) is not None for lay in cfg["io_layouts"]):
                n = ws.max_row or 0
                # prefer the master / first full list
                score = n + (100000 if "MASTER" in ws.title.upper() else 0)
                if score > best[2]:
                    best = ("io", ws.title, score)
    finally:
        wb.close()
    return best[0], best[1]


def pdf_rows(path, pages=None):
    """The tables of a pdf as rows of cells (an IO list printed to pdf)."""
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            return []
    rows = []
    doc = fitz.open(path)
    try:
        for pno, page in enumerate(doc):
            if pages and pno >= pages:
                break
            tabs = []
            for kw in ({}, {"strategy": "text"}):
                try:
                    tabs = page.find_tables(**kw).tables
                except Exception:
                    tabs = []
                if any(t.row_count > 1 and t.col_count > 2 for t in tabs):
                    break
            for t in tabs:
                for r in t.extract():
                    if any(c for c in r):
                        rows.append([clean(c) if c else None for c in r])
    finally:
        doc.close()
    return rows


def classify_pdf(path, cfg):
    """'io' when the first pages hold a table with an IO list heading row."""
    try:
        import pymupdf as fitz
    except ImportError:
        return None
    try:
        doc = fitz.open(path)
        text = " ".join(clean(doc[i].get_text()) for i in range(min(2, len(doc)))).upper()
        doc.close()
    except Exception:
        return None
    for lay in cfg["io_layouts"]:
        c = lay.get("columns", {})
        if any(n in text for n in names(c.get("tag"))) and any(n in text for n in names(c.get("pid"))):
            if io_header(pdf_rows(path, 2), lay) is not None:
                return "io"
    return None


def read_iolist(path, sheet, cfg, log):
    if path.lower().endswith(".pdf"):
        book = {sheet: pdf_rows(path)}
    else:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        book = {ws.title: list(_sheet_rows(ws)) for ws in wb.worksheets
                if ws.title == sheet or any((lay.get("sheets") or lay.get("all_sheets")) and _wanted(lay, ws.title)
                                            for lay in cfg["io_layouts"])}
        wb.close()
    lay = next(l for l in cfg["io_layouts"] if _wanted(l, sheet) and io_header(book[sheet], l) is not None)
    many = lay.get("sheets") or lay.get("all_sheets")
    todo = [t for t in book if _wanted(lay, t) and io_header(book[t], lay) is not None] if many else [sheet]
    out, seen = [], set()
    for title in todo:
        rows = book[title]
        h = io_header(rows, lay)
        hdr = [clean(c).upper() for c in rows[h]]
        col = {k: col_of(hdr, v) for k, v in lay["columns"].items()}
        col = {k: v for k, v in col.items() if v is not None}
        for r in rows[h + 1:]:
            g = lambda k: r[col[k]] if k in col and col[k] < len(r) else None
            tag = clean(g("tag"))
            if not tag or tag in ("0", "-") or tag.upper() == "SPARE" or (key(tag), title) in seen \
                    or tag.upper() in names(lay["columns"].get("tag")):     # a heading row repeated on each page
                continue
            seen.add((key(tag), title))
            rec = {"tag": tag, "key": key(tag), "desc": clean(g("desc")), "pid": pid_of(g("pid"), cfg),
                   "pid_raw": clean(g("pid")),
                   "equip": clean(g("equip")), "system": clean(g("system")), "iotype": clean(g("iotype")),
                   "rectype": clean(g("rectype")), "addr": clean(g("addr")),
                   "eumin": numq(g("eumin")), "eumax": numq(g("eumax")), "units": clean(g("units")),
                   "ll": numq(g("ll")), "l": numq(g("l")), "h": numq(g("h")), "hh": numq(g("hh"))}
            if rec["eumin"] is None and rec["eumax"] is None and "range" in col:
                lo, hi, units = parse_range(g("range"))
                rec["eumin"], rec["eumax"], rec["units"] = lo, hi, rec["units"] or units
            out.append(rec)
    log(f"  {os.path.basename(path)} [{', '.join(todo)}]: {len(out)} IO list points  (layout: {lay.get('name', '?')})")
    return out


def pid_of(v, cfg):
    """Any P&ID reference -> 'PD106A'. Bare '106A' (C&E style) is accepted."""
    s = clean(v).upper()
    if not s or s in ("0", "NONE"):
        return ""
    for rx in ([cfg["pid_regex"]] if isinstance(cfg["pid_regex"], str) else cfg["pid_regex"]):
        m = re.search(rx, s)
        if m:
            return cfg["pid_prefix"] + m.group(1)
    m = re.match(cfg["pid_bare_regex"], s)
    return cfg["pid_prefix"] + m.group(1) if m else ""


def read_ce(path, sheet, cfg, log):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    rows = list(_sheet_rows(ws))
    wb.close()
    lay = next(l for l in cfg["ce_layouts"] if _wanted(l, sheet) and ce_header(rows, l) is not None)
    h = ce_header(rows, lay)
    hdr = [clean(c).upper() for c in rows[h]]
    c_dev = col_of(hdr, lay["device"])
    c_crit = col_of(hdr, lay.get("criterion"))
    c_crit = c_dev + 1 if c_crit is None else c_crit
    c_desc = col_of(hdr, lay.get("description"))
    c_desc = c_dev + 2 if c_desc is None else c_desc
    c_set = col_of(hdr, lay.get("setpoint"))

    def find_above(label):
        for up in range(1, 4):
            rr = [clean(c).upper() for c in rows[h - up]] if h - up >= 0 else []
            c = col_of(rr, label)
            if c is not None:
                return c
        return None

    def cause_col(k):
        c = col_of(hdr, lay.get(k))
        return c if c is not None else find_above(lay.get("above", {}).get(k))
    c_timer, c_pid, c_sys = cause_col("timer"), cause_col("pid"), cause_col("system")
    first_eff = col_of(hdr, lay.get("first_effect_after"))
    if first_eff is None:
        first_eff = max(x for x in (c_desc, c_timer or 0, c_pid or 0, c_sys or 0))
    first_eff += 1
    er = lay.get("effect_rows", {})
    r_tag = h + er.get("tag", 0)
    width = max(len(r) for r in rows[max(0, h - 6):h + 1])
    effects = []
    for c in range(first_eff, width):
        def g(k, c=c):
            if k not in er or not 0 <= h + er[k] < len(rows) or c >= len(rows[h + er[k]]):
                return ""
            return clean(rows[h + er[k]][c])
        t = g("tag")
        if not t:
            continue
        effects.append({"col": c, "tag": t, "keys": expand_tags(t), "pid": pid_of(g("pid"), cfg),
                        "system": g("system"), "desc": g("desc")})
    causes, group = [], ""
    for r in rows[max(h, r_tag) + 1:]:
        at = lambda c: clean(r[c]) if c is not None and c < len(r) else ""
        dev = at(c_dev)
        if not dev:
            if r and clean(r[0]) and not any(clean(x) for x in r[1:8]):
                group = clean(r[0])
            continue
        acts = {}
        for e in effects:
            v = at(e["col"])
            if v:
                acts[e["col"]] = v
        causes.append({"tag": dev, "keys": expand_tags(dev), "crit": clean(at(c_crit) + " " + at(c_set)),
                       "desc": at(c_desc), "timer": at(c_timer),
                       "pid": pid_of(r[c_pid], cfg) if c_pid is not None and c_pid < len(r) else "",
                       "system": at(c_sys), "group": group, "acts": acts})
    log(f"  {os.path.basename(path)} [{sheet}]: {len(causes)} causes, {len(effects)} effects"
        f"  (layout: {lay.get('name', '?')})")
    return {"causes": causes, "effects": effects}


# ---- P&ID -----------------------------------------------------------------
def tesseract_env(tess):
    """A Tesseract that carries its own language data (the copy bundled beside
    the exe does) is pointed at it. Otherwise the environment is left alone."""
    td = os.path.join(os.path.dirname(os.path.abspath(tess)), "tessdata")
    if os.path.isfile(os.path.join(td, "eng.traineddata")):
        env = dict(os.environ)
        env["TESSDATA_PREFIX"] = td
        return env
    return None


def find_tesseract():
    p = shutil.which("tesseract")
    if p:
        return p
    here = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
    for c in (os.path.join(here, "tesseract", "tesseract.exe"),
              r"C:\Program Files\Tesseract-OCR\tesseract.exe",
              r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
        if os.path.exists(c):
            return c
    return None


def _group_lines(words):
    """words: (x0,y0,x1,y1,text,groupkey) -> lines [x0,y0,x1,y1,text]"""
    g = collections.OrderedDict()
    for x0, y0, x1, y1, t, k in words:
        if not t.strip():
            continue
        if k not in g:
            g[k] = [x0, y0, x1, y1, t]
        else:
            a = g[k]
            a[0], a[1], a[2], a[3] = min(a[0], x0), min(a[1], y0), max(a[2], x1), max(a[3], y1)
            a[4] += " " + t
    return list(g.values())


def read_pid_pages(path, cfg, log, use_ocr=True):
    """Per page: {'w','h','lines':[[x0,y0,x1,y1,text],...]} in page fractions."""
    try:
        import pymupdf as fitz      # PyMuPDF 1.24.3 and later
    except ImportError:
        try:
            import fitz             # older PyMuPDF
        except ImportError:
            log("  P&ID skipped: PyMuPDF is not installed")
            return []
    cache = path + ".ocr.json"
    if os.path.exists(cache) and os.path.getmtime(cache) >= os.path.getmtime(path):
        log(f"  {os.path.basename(path)}: using saved text ({os.path.basename(cache)})")
        with open(cache, encoding="utf8") as f:
            return json.load(f)
    doc = fitz.open(path)
    pages, tess, need_ocr, ocr_failed = [], None, False, False
    for pno, page in enumerate(doc):
        w, h = page.rect.width, page.rect.height
        words = [(a / w, b / h, c / w, d / h, t, (bn, ln)) for a, b, c, d, t, bn, ln, wn in page.get_text("words")]
        if len(words) >= 20:
            pages.append({"lines": _group_lines(words)})
            continue
        need_ocr = True
        if not use_ocr:
            pages.append({"lines": []})
            continue
        if tess is None:
            tess = find_tesseract() or False
            if not tess:
                log("  The P&ID is a drawing with no text in it, and the Tesseract text reader")
                log("  was not found on this computer. The P&ID is skipped; screens come from")
                log("  the P&ID numbers in the IO list and C&E. The build carries on.")
            else:
                log(f"  P&ID has no text layer, reading it with Tesseract: {tess}")
        if not tess:
            pages.append({"lines": []})
            continue
        if pno == 0 or (pno + 1) % 10 == 0:
            log(f"  reading drawing text, sheet {pno + 1} of {len(doc)} ...")
        pix = page.get_pixmap(dpi=cfg["ocr_dpi"], colorspace=fitz.csGRAY)
        with tempfile.TemporaryDirectory() as td:
            png = os.path.join(td, "p.png")
            pix.save(png)
            kw = {"creationflags": 0x08000000} if os.name == "nt" else {}
            try:
                # tessedit_create_tsv is what the "tsv" config file sets; asking for it
                # directly means the bundled copy needs no tessdata/configs folder.
                r = subprocess.run([tess, png, "stdout", "--psm", "11", "-c", "tessedit_create_tsv=1"],
                                   capture_output=True, stdin=subprocess.DEVNULL, timeout=600,
                                   env=tesseract_env(tess), **kw)
                out, err, rc = r.stdout, r.stderr, r.returncode
            except (OSError, subprocess.TimeoutExpired) as e:
                out, err, rc = b"", str(e).encode("utf8", "replace"), -1
        if rc != 0 and not ocr_failed:
            ocr_failed = True
            why = clean(err.decode("utf8", "replace"))[:200]
            log(f"  Tesseract could not read sheet {pno + 1} (exit code {rc}): {why}")
        words = []
        for ln in out.decode("utf8", "replace").splitlines()[1:]:
            f = ln.split("\t")
            if len(f) < 12 or f[0] != "5":
                continue
            try:
                x, y, ww, hh = (int(f[6]), int(f[7]), int(f[8]), int(f[9]))
            except ValueError:
                continue
            words.append((x / pix.width, y / pix.height, (x + ww) / pix.width, (y + hh) / pix.height,
                          f[11], (f[2], f[3], f[4])))
        pages.append({"lines": _group_lines(words)})
    doc.close()
    if any(p["lines"] for p in pages):
        try:
            with open(cache, "w", encoding="utf8") as f:
                json.dump(pages, f)
        except OSError:
            pass
    return pages


EQ_RE = re.compile(r"^([A-Z]{1,4})\s?-\s?(\d{3,4}[A-Z]?)((\s*/\s*[A-Z]{0,4}-?\d{0,4}[A-Z]?)*|\s+[A-Z]/[A-Z])$")
NOT_NAME = re.compile(r"^(ON\s*/\s*OFF|RUN|STATUS|NOTE|SKID|TO |FROM |SEE |BY |TYP|FUTURE|\d)", re.I)


def parse_pid(pages, cfg, log):
    """-> sheets {pid: {'page','title','skid'}}, equipment [{tag,name,pid,...}]"""
    pre = cfg["pid_prefix"]
    one = cfg["pid_regex"] if isinstance(cfg["pid_regex"], str) else cfg["pid_regex"][0]
    full = re.compile(cfg.get("pid_drawing_regex") or (r"[A-Z0-9/]+-[A-Z]{1,4}-?" + one + r"(?![0-9])"))

    def fm(text):       # drawing fonts read with odd dashes: normalise, then match
        t = re.sub(r"\s*-+\s*", "-", re.sub(r"[\u2010-\u2015_~]", "-", text.upper()))
        return full.search(t), t
    sheets, equipment, index_titles = collections.OrderedDict(), [], {}
    page_nums, page_guess = [], []
    for pg in pages:
        nums = [(l,) + fm(l[4]) for l in pg["lines"]]
        nums = [(l, m, t) for l, m, t in nums if m]
        page_nums.append(nums)
        if len(nums) >= 10:         # the drawing index
            for l, m, t in nums:
                pid = pre + m.group(1)
                rest = t[m.end():].strip(" .|")
                if len(rest) > 3 and re.search(r"[A-Z]{3}", rest):
                    index_titles.setdefault(pid, rest)
                    continue
                yc = (l[1] + l[3]) / 2
                cand = [o for o in pg["lines"] if o is not l and o[0] >= l[2] - 0.005 and o[0] - l[2] < 0.25
                        and abs((o[1] + o[3]) / 2 - yc) < 0.008 and not fm(o[4])[0]
                        and re.search(r"[A-Za-z]{3}", o[4])]
                index_titles.setdefault(pid, min(cand, key=lambda o: o[0])[4].strip(" .|") if cand else "")
        tb = [(l, m) for l, m, t in nums if l[1] > 0.8 and l[0] > 0.6]
        if tb:
            page_guess.append(pre + max(tb, key=lambda x: x[0][1] + x[0][0])[1].group(1))
        else:                           # unreadable number: keep the rough read for matching
            rough = [re.search(re.escape(pre) + r"(\d{3,6}[A-Z]?)\s*$", fm(l[4])[1]) for l in pg["lines"]
                     if pre and l[1] > 0.8 and l[0] > 0.6]
            rough = [r for r in rough if r]
            page_guess.append(pre + rough[-1].group(1) if rough else None)
    order = sorted(index_titles, key=pid_sort)
    if order:
        # Title block reads can be wrong (3 read as 5 and so on). Sheets run in
        # index order, so line the page reads up against the index as a whole.
        def sim(g, o):
            if g is None:
                return 0
            if g == o:
                return 3
            if g[-1].isalpha() != o[-1].isalpha() or (g[-1].isalpha() and g[-1] != o[-1]):
                return -3
            if len(g) == len(o) and sum(1 for x, y in zip(g, o) if x != y) == 1:
                return 1
            return 1 if difflib.SequenceMatcher(None, g, o).ratio() >= 0.72 else -3
        n, m = len(page_guess), len(order)
        S = [[0] * (m + 1) for _ in range(n + 1)]
        for i in range(1, n + 1):
            S[i][0] = -i
        for j in range(1, m + 1):
            S[0][j] = -j
        for i in range(1, n + 1):
            for j in range(1, m + 1):
                S[i][j] = max(S[i - 1][j - 1] + sim(page_guess[i - 1], order[j - 1]), S[i - 1][j] - 1, S[i][j - 1] - 1)
        page_pid, i, j = [None] * n, n, m
        while i > 0 and j > 0:
            if S[i][j] == S[i - 1][j - 1] + sim(page_guess[i - 1], order[j - 1]):
                page_pid[i - 1] = order[j - 1]
                i, j = i - 1, j - 1
            elif S[i][j] == S[i - 1][j] - 1:
                i -= 1
            else:
                j -= 1
        for p in range(n):              # a sheet the index does not list keeps its own read
            if page_pid[p] is None and page_guess[p] and page_guess[p] not in page_pid \
                    and re.fullmatch(re.escape(pre) + r"\d{3,4}[A-Z]?", page_guess[p]):
                page_pid[p] = page_guess[p]
        fixed = sum(1 for a, b in zip(page_pid, page_guess) if a and a != b)
        if fixed:
            log(f"  P&ID: {fixed} sheet numbers corrected from the drawing index order")
    else:
        page_pid = [g if g and re.fullmatch(re.escape(pre) + r"\d{3,4}[A-Z]?", g) else None for g in page_guess]
    for pno, pg in enumerate(pages):
        lines, nums, pid = pg["lines"], page_nums[pno], page_pid[pno]
        if not pid or pid in sheets:
            continue
        sk = {m.group(1) for l in lines for m in [re.search(r"SKID\s*#\s*(\d+)", l[4].upper())] if m}
        sheets[pid] = {"page": pno + 1, "title": "", "skid": "Skid #" + sk.pop() if len(sk) == 1 else ""}
        if len(nums) >= 10 or re.search(r"DELETED|NOT USED|RESERVED", index_titles.get(pid, "").upper()):
            continue
        # equipment title blocks: tag line, then centred lines right below it
        for l in lines:
            t = l[4].strip().upper()
            m = EQ_RE.match(t)
            if not m or l[1] > 0.86 or m.group(1) not in cfg["equipment_types"]:
                continue
            xc, hgt, yb = (l[0] + l[2]) / 2, l[3] - l[1], l[3]
            below = []
            for o in sorted(lines, key=lambda o: o[1]):
                if o is l or o[1] < yb - hgt * 0.3:
                    continue
                if o[1] - yb > max(hgt * 1.6, 0.012):
                    break
                if abs((o[0] + o[2]) / 2 - xc) < 0.035 and (o[2] - o[0]) < 0.3:
                    below.append(o)
                    yb = o[3]
            if not below or NOT_NAME.match(below[0][4].strip()) or not re.search(r"[A-Za-z]{3}", below[0][4]):
                continue
            name = below[0][4].strip()
            attrs = [b[4].strip() for b in below[1:] if (":" in b[4] or re.search(r"\d", b[4])) and len(b[4].strip()) > 3]
            power = next((a.split(":", 1)[1].strip() for a in attrs if a.upper().startswith(("POWER", "MOTOR", "HP"))
                          and ":" in a), "")
            notes = "; ".join(a.split(":", 1)[1].strip() if ":" in a else a for a in attrs
                              if not a.upper().startswith(("POWER", "MOTOR")))
            keys = expand_tags(t)
            if re.search(r"\d\s*[A-Z]\s*[/-]\s*[A-Z]$", t):     # 'C-5630 A/B': one line item
                equipment.append({"tag": re.sub(r"\s+", " ", t), "key": keys[-1], "name": name.title(), "pid": pid,
                                  "skid": sheets[pid]["skid"], "power": power, "notes": notes})
                continue
            base = [k for k in keys]
            if len(base) > 1:
                name = re.sub(r"(?i)(pump|filter|auger|fan|tank|cooler)s$", r"\1", name)
            for i, k in enumerate(base):
                sp = split_tag(k)
                tag = f"{sp[0]}-{sp[1]}{sp[2]}" if sp else t
                nm = name
                if len(base) > 1 and i < 26 and not re.search(r"\b[A-Z]$", name):
                    nm = f"{name} {chr(65 + i)}" if not tag[-1].isalpha() else name
                equipment.append({"tag": tag, "key": k, "name": nm.title(), "pid": pid,
                                  "skid": sheets[pid]["skid"], "power": power, "notes": notes})
    for pid, t in index_titles.items():
        if pid in sheets:
            sheets[pid]["title"] = t
        else:
            sheets[pid] = {"page": None, "title": t, "skid": ""}
    # de-duplicate equipment (keep first sheet it is titled on)
    seen, eq = set(), []
    for e in equipment:
        if e["key"] not in seen:
            seen.add(e["key"])
            eq.append(e)
    if pages:
        log(f"  P&ID: {len([s for s in sheets.values() if s['page']])} sheets identified, "
            f"{len(index_titles)} index titles, {len(eq)} equipment title blocks")
    return sheets, eq


# --------------------------------------------------------------------------
# the build
# --------------------------------------------------------------------------
def pid_sort(p):
    m = re.search(r"(\d+)([A-Z]?)$", p or "")
    return (int(m.group(1)), m.group(2)) if m else (99999, "")


def camel(s):
    return "".join(w[:1].upper() + w[1:] for w in re.split(r"[^A-Za-z0-9]+", s) if w)


def load_config(folder, write=False):
    """Defaults, overlaid with hmi_build/hmibuild_config.json when it exists.
    A key in the file replaces the default of the same name."""
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    cfgp = os.path.join(folder, "hmi_build", "hmibuild_config.json")
    if os.path.exists(cfgp):
        with open(cfgp, encoding="utf8") as f:
            try:
                cfg.update(json.load(f))
            except ValueError as e:
                raise RuntimeError(f"hmi_build/hmibuild_config.json is not valid JSON: {e}")
    elif write:
        with open(cfgp, "w", encoding="utf8") as f:
            json.dump(cfg, f, indent=2)
    return cfg


# IO list points that are part of a motor or valve device: run status, start, speed, limit switches
CARRIED = ("XA", "XS", "XY", "SI", "SIC", "SC", "HS", "ZSO", "ZSC", "UA", "II", "YA")
BASIC_TYPES = {"BOOL", "SINT", "INT", "DINT", "LINT", "REAL", "STRING", "TIMER", "COUNTER", "MESSAGE", "CONTROL"}
# Used when a job's own endings are not known: AC_3300A_FO -> AC_3300A, BT_1904F_Trip -> BT_1904F
ANY_SUFFIX = r"(?:(?<=\d)|(?<=\d[A-Za-z]))_[A-Za-z]+\d*$"
ROLE_WORDS = (("trip", r"TRIP|INTERLOCK|INTLK"), ("pid", r"PID|LOOP"), ("motor", r"MOTOR|MTR|VFD|DRIVE|PUMP"),
              ("valve", r"VALVE|VLV"), ("analog", r"ANALOG_?IN|^AI|ANALOGVALUE"), ("output", r"DIGITAL_?OUT|^DO"))


def save_config(folder, changes):
    """Writes these settings into hmi_build/hmibuild_config.json, keeping the rest."""
    cfgp = os.path.join(folder, "hmi_build", "hmibuild_config.json")
    try:
        with open(cfgp, encoding="utf8") as f:
            doc = json.load(f)
    except (OSError, ValueError):
        doc = json.loads(json.dumps(DEFAULT_CONFIG))
    doc.update(changes)
    with open(cfgp, "w", encoding="utf8") as f:
        json.dump(doc, f, indent=2)


def infer_pid_numbering(io):
    """No IO list drawing number fits the configured pattern: work the pattern
    out from the drawing numbers themselves. '7700-0000-0102' -> sheet '102'."""
    pre = collections.Counter()
    for r in io:
        m = re.match(r"^(.*[-_ .])0*(\d{2,4}[A-Z]?)$", r.get("pid_raw", "").upper())
        if m:
            pre[m.group(1)] += 1
    if not pre or pre.most_common(1)[0][1] < max(3, 0.5 * sum(1 for r in io if r.get("pid_raw"))):
        return None
    rx = re.escape(pre.most_common(1)[0][0]).replace("\\ ", " ") + r"0*(\d{2,4}[A-Z]?)(?![0-9])"
    return {"pid_regex": rx, "pid_drawing_regex": rx, "pid_prefix": "", "pid_bare_regex": r"^0*(\d{2,4}[A-Z]?)\b"}


def infer_device_types(plcs, io, ce, cfg):
    """No PLC data type in udt_map is used in these exports: work out which
    data types are devices. A type is a device type when most of its tags are
    named like instrument or equipment tags, or several are on the IO list or
    C&E. Returns settings to lay over the config, and a line for each type."""
    known = {r["key"] for r in io} | {k for c in ce["causes"] for k in c["keys"]} | \
        {k for e in ce["effects"] for k in e["keys"]}
    by_type = collections.defaultdict(list)
    for plc in plcs:
        for t in plc["tags"]:
            if t["dt"] not in BASIC_TYPES and t["dt"] not in cfg["module_map"]:
                by_type[t["dt"]].append(t["name"])
    types, lines = {}, []
    for dt, tag_names in by_type.items():
        keys = [key(re.sub(ANY_SUFFIX, "", n)) for n in tag_names]
        shaped = sum(1 for k in keys if split_tag(k))
        hits = sum(1 for k in keys if k in known)
        if (shaped >= 0.5 * len(keys) and (shaped >= 2 or hits)) or hits >= max(2, 0.2 * len(keys)):
            types[dt] = dt
            lines.append((len(keys), f"{dt} ({len(keys)} tags, {hits} on the IO list or C&E)"))
    if not types:
        return None, []
    roles = {k: [] for k in cfg["udt_roles"]}
    for dt in types:
        for role, words in ROLE_WORDS:
            if re.search(words, dt.upper()):
                roles.setdefault(role, []).append(dt)
                break
    order = [dt for role in ("motor", "valve", "pid") for dt in sorted(roles.get(role, []))]
    order += sorted(dt for dt in types if dt not in order and dt not in roles.get("trip", []))
    order += sorted(roles.get("trip", []))
    ignore = list(cfg["ignore_tags"])
    return ({"udt_map": types, "udt_roles": roles, "udt_order": order, "trip_suffix": ANY_SUFFIX,
             "ignore_spare_descriptions": True, "ignore_tags": ignore},
            [l for n, l in sorted(lines, reverse=True)])


def io_kind(r):
    """AI, AO, DI or DO for an IO list record, and whether its signal type said so."""
    t = (r.get("iotype") or "").upper().strip()
    for k in ("AO", "AI", "DO", "DI"):
        if re.match(k + r"(?![A-Z])", t) or re.match({"A": "ANALOG", "D": "(DIGITAL|DISCRETE)"}[k[0]] + r"\W*"
                                                     + {"I": "IN", "O": "OUT"}[k[1]], t):
            return k, True
    if re.match(r"(RTD|TC|T/C|THERMOCOUPLE|4-20)", t):
        return "AI", True
    return ("AI" if r.get("eumax") is not None else "DI"), False


def discover(folder, log, cfg=None):
    found = {"l5x": [], "io": None, "ce": None, "pdf": [], "xlsx": []}
    for fn in sorted(os.listdir(folder)):
        p = os.path.join(folder, fn)
        if not os.path.isfile(p) or fn.startswith("~$"):
            continue
        low = fn.lower()
        if low.endswith(".l5x"):
            found["l5x"].append(p)
        elif low.endswith((".xlsx", ".xlsm")):
            kind, sheet = classify_xlsx(p, cfg)
            found["xlsx"].append(fn)
            if kind == "io" and not found["io"]:
                found["io"] = (p, sheet)
            elif kind == "ce" and not found["ce"]:
                found["ce"] = (p, sheet)
        elif low.endswith(".pdf"):
            found["pdf"].append(p)
    if not found["io"]:                 # an IO list printed to pdf
        for p in list(found["pdf"]):
            if classify_pdf(p, cfg or DEFAULT_CONFIG) == "io":
                found["io"] = (p, "pdf")
                found["pdf"].remove(p)
                break
    found["gwbk"] = sorted((os.path.join(folder, fn) for fn in os.listdir(folder) if fn.lower().endswith(".gwbk")),
                           key=os.path.getmtime, reverse=True)
    pid_named = [p for p in found["pdf"] if re.search(r"p&id|pid|[-_ ]pd", os.path.basename(p).lower())]
    found["pdf"] = pid_named or found["pdf"]
    return found


def build(folder, log=None, use_ocr=True, gateway=None):
    """Reads the folder and writes the HMI Build Workbook, tag import and
    screen plan. With gateway (what read_gateway returned) it only reads and
    places, writes nothing, and the PLC export is optional: that is the
    document half of the upgrade workbook."""
    warnings.simplefilter("ignore")
    log = log or Log()
    if not str(folder or "").strip() or not os.path.isdir(folder):
        raise RuntimeError(f"Folder not found: {folder or '(none given)'}")
    folder = os.path.abspath(folder)
    outdir = os.path.join(folder, "hmi_build")
    os.makedirs(outdir, exist_ok=True)
    cfg = load_config(folder, write=True)

    if gateway is None:
        log(f"{APP} {VERSION}")
        log(f"Folder: {folder}")
    src = discover(folder, log, cfg)
    if not src["l5x"] and not src["io"] and gateway is None:
        raise RuntimeError("No .L5X file and no IO list found in the folder. One of them is needed: "
                           "devices come from the PLC export or, without it, from the IO list.")
    if not src["l5x"]:
        log("  no L5X in the folder: the comparison is against the IO list only" if gateway is not None else
            "  no L5X in the folder: the devices are taken from the IO list")
    log("Reading sources")
    plcs = [read_l5x(p, cfg, log) for p in src["l5x"]]
    io = read_iolist(src["io"][0], src["io"][1], cfg, log) if src["io"] else []
    learned = {}
    if gateway is not None and plcs:
        # the gateway already says which UDT each PLC data type is shown with
        seen = collections.defaultdict(collections.Counter)
        by_name = {key(g["name"]): g["type"] for g in gateway["instances"]}
        for plc in plcs:
            for t in plc["tags"]:
                if key(t["name"]) in by_name and t["dt"] not in BASIC_TYPES:
                    seen[t["dt"]][by_name[key(t["name"])]] += 1
        got = {dt: c.most_common(1)[0][0] for dt, c in seen.items()
               if dt not in cfg["udt_map"] and dt not in cfg["module_map"] and sum(c.values()) >= 2}
        if got:
            cfg["udt_map"] = dict(cfg["udt_map"], **got)
            log("  UDT for PLC data types not in udt_map, taken from the gateway's own tags: "
                + ", ".join(f"{k} -> {v}" for k, v in sorted(got.items())))
    if io and not any(r["pid"] for r in io):
        got = infer_pid_numbering(io)
        if got:
            cfg.update(got)
            learned.update(got)
            for r in io:
                r["pid"] = pid_of(r["pid_raw"], cfg)
            log(f"  The drawing numbers in the IO list do not fit the configured pattern, so the pattern was")
            log(f"  taken from them: {got['pid_regex']}  (for example {next(r['pid_raw'] for r in io if r['pid'])}"
                f" is sheet {next(r['pid'] for r in io if r['pid'])})")
    ce = read_ce(src["ce"][0], src["ce"][1], cfg, log) if src["ce"] else {"causes": [], "effects": []}
    left_out = [re.compile(x) for x in cfg["ignore_tags"]]
    if not any(t["dt"] in cfg["udt_map"] and not any(rx.search(t["name"]) for rx in left_out)
               and not re.fullmatch(re.escape(t["dt"]) + r"_?\d{1,2}", t["name"])
               for plc in plcs for t in plc["tags"]):
        got, lines = infer_device_types(plcs, io, ce, cfg)
        if got:
            cfg.update(got)
            learned.update(got)
            log("  No PLC data type listed in udt_map is used in these exports, so the device types were")
            log("  worked out from the tag names. The Ignition UDT is assumed to have the same name:")
            for l in lines:
                log(f"    {l}")
    if learned:
        save_config(folder, learned)
        log("  These settings were saved in hmi_build/hmibuild_config.json. Correct them there: UDT names")
        log("  in udt_map, and remove any data type that is not a device.")
    looked = f" Workbooks looked at: {', '.join(src['xlsx'])}." if src["xlsx"] else " There is no xlsx in the folder."
    if not src["io"]:
        want = " or ".join("'" + "' + '".join(names(l["columns"].get(k))[0] for k in ("tag", "pid")) + "'"
                           for l in cfg["io_layouts"] if l["columns"].get("tag") and l["columns"].get("pid"))
        log(f"  no IO list found: no sheet has a heading row with {want}.{looked}")
        log("  If this job's IO list is laid out differently, add its headings to io_layouts in")
        log("  hmi_build/hmibuild_config.json (see USER-GUIDE.txt).")
    if not src["ce"]:
        want = " or ".join(f"'{names(l['device'])[0]}'" for l in cfg["ce_layouts"] if l.get("device"))
        log(f"  no C&E found: no sheet has a heading row with {want}.{looked}")
        log("  A different layout can be described in ce_layouts in hmi_build/hmibuild_config.json.")
    pages = []
    for p in src["pdf"]:
        pages += read_pid_pages(p, cfg, log, use_ocr)
    sheets, equipment = parse_pid(pages, cfg, log)

    alias = cfg["aliases"]

    def canon(k):
        sp = split_tag(k)
        return (alias.get(sp[0], sp[0]) + sp[1] + sp[2]) if sp else k

    # ---- lookup tables ------------------------------------------------
    by_key, by_canon = {}, {}          # tag key -> (pid, source, io record or None)
    num_idx = collections.defaultdict(collections.Counter)
    eq_pid = collections.defaultdict(collections.Counter)

    def learn(k, pid, source, rec=None, weight=1):
        if not k:
            return
        if pid:
            by_key.setdefault(k, (pid, source, rec))
            by_canon.setdefault(canon(k), (pid, source, rec))
            sp = split_tag(k)
            if sp:
                num_idx[sp[1] + sp[2]][pid] += weight
                num_idx[sp[1]][pid] += weight
        elif rec is not None:
            by_key.setdefault(k, ("", source, rec))
    for r in io:
        learn(r["key"], r["pid"], "IO list", r, 3)
        for ek in expand_tags(r["equip"]):
            if r["pid"]:
                eq_pid[ek][r["pid"]] += 1
    for c in ce["causes"]:
        for k in c["keys"]:
            learn(k, c["pid"], "C&E cause")
    for e in ce["effects"]:
        for k in e["keys"]:
            learn(k, e["pid"], "C&E effect")
            if e["pid"]:
                eq_pid[k][e["pid"]] += 2
    for e in equipment:
        eq_pid[e["key"]][e["pid"]] += 5
    io_rec = {r["key"]: r for r in io}
    io_canon = {}
    for r in io:
        io_canon.setdefault(canon(r["key"]), r)

    def top(counter, k=None):
        if not counter:
            return ""
        sp = split_tag(k) if k else None
        near = num_idx.get(sp[1], {}) if sp else {}
        return sorted(counter.items(), key=lambda kv: (-kv[1], -near.get(kv[0], 0), pid_sort(kv[0])))[0][0]

    def locate(name, desc):
        k = key(re.sub(cfg["trip_suffix"], "", name, flags=re.I))
        sp = split_tag(k)
        hit = by_key.get(k)
        if hit and hit[0] and hit[1] == "IO list":
            return hit[0], hit[1]
        if sp and sp[0] in cfg["equipment_types"]:     # a motor or package named for its equipment
            for kk in (k, sp[0] + sp[1]):
                if eq_pid.get(kk):
                    return top(eq_pid[kk], kk), "equipment tag"
        for kk, why in ((k, ""), (canon(k), " (alias)")):
            hit = by_key.get(kk) or by_canon.get(kk)
            if hit and hit[0]:
                return hit[0], hit[1] + why
        if sp and sp[2]:
            base = sp[0] + sp[1]
            hit = by_key.get(base) or by_canon.get(canon(base))
            if hit and hit[0]:
                return hit[0], hit[1] + " (base tag)"
        for kk in ([k] + ([sp[0] + sp[1]] if sp else [])):
            if eq_pid.get(kk):
                return top(eq_pid[kk], kk), "equipment tag"
        first = (desc or "").split("\n")[0]
        for kk in expand_tags(first):
            for k2 in (kk, (split_tag(kk) or ("", "", ""))[0] + (split_tag(kk) or ("", "", ""))[1]):
                if eq_pid.get(k2):
                    return top(eq_pid[k2], k2), "equipment in PLC description"
        if sp:
            for n in (sp[1] + sp[2], sp[1]):
                if num_idx.get(n):
                    return top(num_idx[n]), "loop number"
            for kk in expand_tags(first):
                s2 = split_tag(kk)
                if s2 and num_idx.get(s2[1]):
                    return top(num_idx[s2[1]]), "equipment number in PLC description"
        return "", "not located"

    # ---- devices from the PLC ----------------------------------------
    ignore = [re.compile(x) for x in cfg["ignore_tags"]]
    devices, modules, unmapped = [], [], collections.Counter()
    basic = BASIC_TYPES
    skip_spares = cfg.get("ignore_spare_descriptions")
    for plc in plcs:
        for t in plc["tags"]:
            if any(rx.search(t["name"]) for rx in ignore) or re.fullmatch(re.escape(t["dt"]) + r"_?\d{1,2}", t["name"]):
                continue
            if t["dt"] in cfg["module_map"]:
                modules.append({"name": t["name"], "udt": cfg["module_map"][t["dt"]], "topic": plc["topic"],
                                "desc": clean(t["desc"])})
                continue
            if t["dt"] not in cfg["udt_map"]:
                if t["dt"] not in basic:
                    unmapped[t["dt"]] += 1
                continue
            if skip_spares and clean(t["desc"]).upper() in ("SPARE", "SPARES", "NOT USED"):
                continue
            pid, why = locate(t["name"], t["desc"])
            k = key(t["name"])
            rec = io_rec.get(k) or io_canon.get(canon(k))
            devices.append({"name": t["name"], "key": k, "udt": cfg["udt_map"][t["dt"]], "dt": t["dt"],
                            "topic": plc["topic"], "pid": pid, "why": why, "rec": rec,
                            "desc": (rec["desc"] if rec and rec["desc"] else clean(t["desc"])),
                            "plc": t})
    if not plcs and gateway is None:
        # no PLC export: one device per IO list point, its UDT from the signal type
        seen_keys = set()
        for r in io:
            if r["key"] in seen_keys or (skip_spares and r["desc"].upper() in ("SPARE", "SPARES", "NOT USED")):
                continue
            seen_keys.add(r["key"])
            kind, sure = io_kind(r)
            name = re.sub(r"[^A-Za-z0-9]+", "_", r["tag"]).strip("_")
            pid, why = locate(name, r["desc"])
            devices.append({"name": name, "key": r["key"], "udt": cfg["io_udt"].get(kind, kind), "dt": "",
                            "topic": cfg["topics"].get(r["system"]) or r["system"] or "PLC", "pid": pid, "why": why,
                            "rec": r, "desc": r["desc"], "plc": {}, "guess": "" if sure else
                            f"signal type '{r['iotype'] or '(blank)'}' is not AI, AO, DI or DO"})
        n = sum(1 for d in devices if d["guess"])
        log(f"Devices taken from the IO list: {len(devices)}  (one per IO point; the UDT is from the signal type)")
        if n:
            log(f"  {n} of them have a signal type that is not AI, AO, DI or DO; their UDT is a guess from the")
            log("  range (a range means analog). They are listed on the Exceptions sheet.")
        log("  Motors, valves and PID loops are not put together from their points without the PLC export,")
        log("  and there are no IO modules. Build again when the L5X is available.")
    else:
        log(f"Devices found in the PLC exports: {len(devices)}  (modules: {len(modules)})")
    if unmapped and len(devices) < sum(unmapped.values()):
        log("  PLC data types that are not in udt_map (the most used): "
            + ", ".join(f"{dt} ({n})" for dt, n in unmapped.most_common(12)))
        log("  If any of these are devices, add them to udt_map in hmi_build/hmibuild_config.json and build")
        log("  again. They are all listed on the Exceptions sheet.")

    # ---- screen plan ---------------------------------------------------
    used = collections.Counter(d["pid"] for d in devices if d["pid"])
    all_pids = sorted(set(used) | {p for p, s in sheets.items() if s["page"]} | set(sheets), key=pid_sort)
    planp = os.path.join(outdir, "screen_plan.xlsx")
    plan, overrides = {}, {}
    plan_was_read = os.path.exists(planp)
    if plan_was_read:
        plan, overrides = read_plan(planp)
        log(f"Screen plan read: {os.path.basename(planp)} ({len(set(v['screen'] for v in plan.values() if v['screen']))} screens)")
    eq_by_pid = collections.defaultdict(list)
    for e in equipment:
        eq_by_pid[e["pid"]].append(e)
    proposed = propose(all_pids, used, sheets, eq_by_pid)
    for p in all_pids:
        if p not in plan:
            plan[p] = proposed[p]
    for p in plan:
        v = plan[p]
        if v["screen"] and not v.get("folder"):
            v["folder"] = camel(v["screen"])
        if v["screen"] and not v.get("area"):
            v["area"] = "Process"

    # ---- assign devices to screens -------------------------------------
    wild = [(p, s) for p, s in overrides.items() if "*" in p or "?" in p]
    for d in devices:
        ov = overrides.get(d["key"]) or next((scr for pat, scr in wild if fnmatch.fnmatchcase(d["name"].upper(), pat)), None)
        if ov:
            d["screen"], d["why"] = ov, "tag override in screen plan"
            d["folder"] = next((v["folder"] for v in plan.values() if v["screen"] == ov), camel(ov))
            d["area"] = next((v["area"] for v in plan.values() if v["screen"] == ov), "Process")
        elif d["pid"] and plan.get(d["pid"], {}).get("screen"):
            v = plan[d["pid"]]
            d["screen"], d["folder"], d["area"] = v["screen"], v["folder"], v["area"]
        else:
            d["screen"], d["folder"], d["area"] = "", "", ""

    # ---- screens ---------------------------------------------------------
    screens = collections.OrderedDict()
    for p in sorted(plan, key=pid_sort):
        v = plan[p]
        if not v["screen"]:
            continue
        s = screens.setdefault(v["screen"], {"name": v["screen"], "area": v["area"], "folder": v["folder"],
                                             "pids": [], "tags": []})
        s["pids"].append(p)
    for d in devices:
        if d["screen"]:
            s = screens.setdefault(d["screen"], {"name": d["screen"], "area": d["area"], "folder": d["folder"],
                                                 "pids": [], "tags": []})
            s["tags"].append(d)
    codes, seq = {}, collections.Counter()
    for s in screens.values():
        a = s["area"]
        if a not in codes:
            w = [x for x in re.split(r"[^A-Za-z0-9]+", a) if x]
            c = (w[0][0] + (w[1][0] if len(w) > 1 else w[0][1:2])).upper() if w else "PR"
            while c in codes.values() or c == "M":
                c = c[0] + chr((ord(c[-1]) - 64) % 26 + 65)
            codes[a] = c
        seq[a] += 1
        s["id"] = f"{codes[a]}-{seq[a]:03d}"
    std = [{"id": f"M-{i + 1:03d}", "name": n} for i, n in enumerate(
        cfg["standard_screens"][:2] + [f"{t} IO" for t in ([p["topic"] for p in plcs] or sorted({d["topic"] for d in devices}))]
        + cfg["standard_screens"][2:])]

    if not plan_was_read and gateway is None:
        write_plan(planp, plan, used, sheets)
        log(f"Screen plan written: {os.path.basename(planp)}  (edit the Screen Name column and run again)")

    project = os.path.commonprefix([p["controller"] or "" for p in plcs]).strip("_ ") or \
        (plcs[0]["controller"] if plcs else "") or (gateway or {}).get("name") or \
        re.sub(r"[^A-Za-z0-9]+", "_", os.path.basename(folder)).strip("_") or "Project"
    result = {"project": project, "plcs": plcs, "devices": devices, "modules": modules, "screens": screens,
              "std": std, "plan": plan, "sheets": sheets, "equipment": equipment, "io": io, "ce": ce,
              "unmapped": unmapped, "cfg": cfg, "num_idx": num_idx, "src": src, "used": used, "eq_pid": eq_pid, "canon": canon}
    if gateway is not None:
        return result
    xl = os.path.join(outdir, f"{project}_HMI_Build_Workbook.xlsx")
    write_workbook(xl, result, log)
    tj = os.path.join(outdir, f"{project}_ignition_tags.json")
    write_tags_json(tj, result)
    placed = sum(1 for d in devices if d["screen"])
    log(f"Screens: {len(screens)} process, {len(std)} standard")
    log(f"Devices placed on a screen: {placed} of {len(devices)}")
    log(f"Workbook: {xl}")
    log(f"Tag import: {tj}")
    result["workbook"], result["tags_json"], result["plan_path"] = xl, tj, planp
    return result


def nice(name):
    """Drawing title -> screen name: 'ESD, FIRE & GAS DETECTION' -> 'ESD Fire and Gas Detection'"""
    out = []
    for w in re.sub(r"[,/]", " ", name.replace("&", " and ")).split():
        u = w.upper()
        if re.search(r"\d", u):
            out.append(u)
        elif u in ("AND", "OF", "THE"):
            out.append(u.lower())
        elif len(u) <= 3 and (not re.search(r"[AEIOUY]", u) or re.search(r"\d", u) or u in ("ESD", "VRU", "KOD", "PAM", "HMO")):
            out.append(u)
        else:
            out.append(u.capitalize() if not re.search(r"-", u) else "-".join(x.capitalize() for x in u.split("-")))
    return " ".join(out).strip(" -") or name


def propose(all_pids, used, sheets, eq_by_pid):
    """First guess at screens, from the drawings alone:
    lettered sheets (PD106A) join their base sheet, and neighbouring drawings
    whose titles start the same way (FEED SEPARATOR / FEED SEPARATOR PUMPS) share
    a screen. Sheets with no devices and no equipment get no screen."""
    stop = {"AND", "THE", "OF", "SYSTEM", "PACKAGE"}

    def stems(t):
        return [w[:6] for w in re.findall(r"[A-Z0-9]+", t.upper()) if w not in stop]
    groups = collections.OrderedDict()
    for p in all_pids:
        groups.setdefault(re.sub(r"[A-Z]$", "", p), []).append(p)
    glist = []
    for base, ps in groups.items():
        live = [p for p in ps if used.get(p) or eq_by_pid.get(p)]
        title = next((sheets[p]["title"] for p in ps if p in sheets and sheets[p]["title"]), "")
        glist.append({"pids": ps, "live": live, "title": title,
                      "titles": [sheets[p]["title"] for p in live if p in sheets and sheets[p]["title"]] or [title]})
    first_count = collections.Counter(stems(g["title"])[0] for g in glist if g["live"] and stems(g["title"]))
    merged = []
    for g in glist:
        if not g["live"]:
            merged.append({"pids": g["pids"], "live": [], "titles": [g["title"]]})
            continue
        g["titles"] = list(dict.fromkeys(g["titles"]))
        prev = next((m for m in reversed(merged) if m["live"]), None)
        a, b = stems(g["title"]), stems(prev["titles"][0] if len(prev["pids"]) == len(prev.get("first", prev["pids"])) else prev["titles"][-1]) if prev else []
        same = a and b and (a[:2] == b[:2] and len(a) >= 2 and len(b) >= 2
                            or (a[0] == b[0] and first_count[a[0]] <= 4 and (len(a) == 1 or len(b) == 1 or first_count[a[0]] <= 3)))
        if prev and same and merged[-1] is prev:
            prev["pids"] += g["pids"]
            prev["live"] += g["live"]
            prev["titles"] += g["titles"]
        else:
            merged.append({"pids": list(g["pids"]), "live": list(g["live"]), "titles": list(g["titles"])})
    out = {}
    for m in merged:
        ts = [t for t in m["titles"] if t]
        if len(ts) > 1:
            words = [re.findall(r"[A-Za-z0-9/&-]+", t) for t in ts]
            n = 0
            while all(len(w) > n for w in words) and len({w[n].upper()[:6] for w in words}) == 1:
                n += 1
            name = " ".join(words[0][:n]) if n else ts[0]
        else:
            name = ts[0] if ts else next((e["name"] for p in m["pids"] for e in eq_by_pid.get(p, [])), m["pids"][0])
        name = nice(name)
        for p in m["pids"]:
            out[p] = {"screen": name if p in m["live"] else "", "area": "", "folder": ""}
    return out


# --------------------------------------------------------------------------
# screen plan file
# --------------------------------------------------------------------------
def read_plan(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    plan, overrides = {}, {}
    ws = wb["Screen Plan"]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and r[0]:
            plan[clean(r[0])] = {"screen": clean(r[2]), "area": clean(r[3]), "folder": clean(r[4])}
    if "Tag Overrides" in wb.sheetnames:
        for r in wb["Tag Overrides"].iter_rows(min_row=2, values_only=True):
            if r and r[0] and r[1]:
                t = clean(r[0]).upper()
                overrides[t if ("*" in t or "?" in t) else key(t)] = clean(r[1])
    return plan, overrides


def write_plan(path, plan, used, sheets):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Screen Plan"
    rows = [["P&ID", "Drawing Title", "Screen Name", "Area", "Tag Folder", "Devices"]]
    for p in sorted(plan, key=pid_sort):
        v = plan[p]
        rows.append([p, sheets.get(p, {}).get("title", ""), v["screen"], v.get("area", ""), v.get("folder", ""),
                     used.get(p, 0)])
    fill_sheet(ws, rows, [10, 48, 34, 28, 28, 9])
    ws2 = wb.create_sheet("Tag Overrides")
    fill_sheet(ws2, [["PLC Tag", "Screen Name"]], [24, 34])
    ws3 = wb.create_sheet("How To")
    fill_sheet(ws3, [["How to use this file"],
                     ["Screen Plan: one row per P&ID sheet. Give sheets the same Screen Name to put them on one screen."],
                     ["Leave Screen Name blank for a sheet that gets no screen (title page, legend)."],
                     ["Area groups screens under an overview and sets the Screen ID prefix."],
                     ["Tag Folder is the Ignition tag folder for the screen. Blank = Screen Name without spaces."],
                     ["Tag Overrides: put one PLC tag on a different screen than its P&ID sheet. Wildcards work: ESD_*  *_PS"],
                     ["Save, close, then run HMIDEVBOOK again. Delete this file to start from a fresh proposal."]], [110])
    wb.save(path)


# --------------------------------------------------------------------------
# outputs
# --------------------------------------------------------------------------
def fill_sheet(ws, rows, widths=None, wrap_cols=()):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    thin = Side(style="thin", color="BBBBBB")
    for r in rows:
        ws.append(["" if c is None else c for c in r])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        c.border = Border(bottom=thin)
    ws.freeze_panes = "A2"
    if len(rows) > 1 and len(rows[0]) > 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(rows[0]))}{len(rows)}"
    for i, w in enumerate(widths or []):
        ws.column_dimensions[get_column_letter(i + 1)].width = w
    for ci in wrap_cols:
        for row in ws.iter_rows(min_row=2, min_col=ci, max_col=ci):
            row[0].alignment = Alignment(wrap_text=True, vertical="top")




def write_workbook(path, R, log):
    import openpyxl
    cfg, screens, devices = R["cfg"], R["screens"], R["devices"]
    UDT_ORDER = list(cfg["udt_order"])
    UDT_ORDER += sorted({d["udt"] for d in devices} - set(UDT_ORDER))
    udt_rank = UDT_ORDER.index
    role = lambda r: tuple(cfg["udt_roles"].get(r, []))
    untrip = lambda name: key(re.sub(cfg["trip_suffix"], "", name, flags=re.I))
    wb = openpyxl.Workbook()
    eq_by_pid = collections.defaultdict(list)
    for e in R["equipment"]:
        eq_by_pid[e["pid"]].append(e)

    # 1 Screen Index
    ws = wb.active
    ws.title = "Screen Index"
    udts = [u for u in UDT_ORDER if any(d["udt"] == u for d in devices)]
    rows = [["Screen ID", "Area", "Screen Name", "Tag Folder", "P&ID Reference", "Major Equipment", "Devices"] + udts]
    for s in R["std"]:
        rows.append([s["id"], "Main", s["name"], "", "", "", ""] + [""] * len(udts))
    for s in screens.values():
        cnt = collections.Counter(d["udt"] for d in s["tags"])
        eq = [e["tag"] for p in s["pids"] for e in eq_by_pid.get(p, [])]
        if not eq:
            eq = sorted({d["rec"]["equip"] for d in s["tags"] if d["rec"] and d["rec"]["equip"]})
        rows.append([s["id"], s["area"], s["name"], s["folder"], ", ".join(s["pids"]), ", ".join(eq),
                     len(s["tags"])] + [cnt.get(u, "") for u in udts])
    fill_sheet(ws, rows, [10, 24, 34, 28, 26, 60, 9] + [9] * len(udts), wrap_cols=(6,))

    # 2 Screen Tags
    ws = wb.create_sheet("Screen Tags")
    rows = [["Screen ID", "Screen Name", "Tag Folder", "PLC Tag", "UDT", "Topic", "Tag Path", "Description",
             "Instrument Tag", "P&ID", "Equipment", "IO Type", "PLC Address", "Units", "EU Min", "EU Max",
             "LL", "L", "H", "HH", "Placed By"]]
    sid = {s["name"]: s["id"] for s in screens.values()}
    order = {s["name"]: i for i, s in enumerate(screens.values())}
    for d in sorted(devices, key=lambda d: (order.get(d["screen"], 9999), udt_rank(d["udt"]), d["name"])):
        r, t = d["rec"] or {}, d["plc"]
        pick = lambda a, b: r.get(a) if r.get(a) is not None else t.get(b)
        rows.append([sid.get(d["screen"], ""), d["screen"] or "(not placed)", d["folder"], d["name"], d["udt"],
                     f"[{d['topic']}]", f"[default]{d['folder']}/{d['name']}" if d["folder"] else "",
                     d["desc"], r.get("tag", ""), d["pid"], r.get("equip", ""), r.get("iotype", ""),
                     r.get("addr", ""), r.get("units", ""), pick("eumin", "EUMin"), pick("eumax", "EUMax"),
                     pick("ll", "LLLimit"), pick("l", "LLimit"), pick("h", "HLimit"), pick("hh", "HHLimit"),
                     d["why"]])
    fill_sheet(ws, rows, [10, 30, 26, 20, 11, 8, 44, 52, 14, 9, 14, 8, 20, 9, 9, 9, 8, 8, 8, 8, 30])

    # 3 Equipment Master
    ws = wb.create_sheet("Equipment Master")
    rows = [["Tag", "Description", "Type", "Screen ID", "Screen Name", "P&ID", "Skid", "HP/kW", "Notes", "PLC Tag", "UDT"]]
    dev_by_key = {d["key"]: d for d in devices}
    eqs = list(R["equipment"])
    if not eqs:                         # no drawing text: fall back to IO list and motors
        seen = set()
        for k, c in sorted(R["eq_pid"].items(), key=lambda kv: pid_sort(max(kv[1], key=kv[1].get))):
            sp = split_tag(k)
            if sp and k not in seen and sp[0] in cfg["equipment_types"]:
                seen.add(k)
                d = dev_by_key.get(k)
                eqs.append({"tag": f"{sp[0]}-{sp[1]}{sp[2]}", "key": k, "name": d["desc"] if d else "",
                            "pid": max(c, key=c.get), "skid": "", "power": "", "notes": ""})
    for e in eqs:
        sp = split_tag(e["key"]) or ("", "", "")
        v = R["plan"].get(e["pid"], {})
        d = dev_by_key.get(e["key"]) or next((x for x in devices if x["key"].startswith(e["key"])
                                              and x["udt"] in role("motor")), None)
        rows.append([e["tag"], e["name"], cfg["equipment_types"].get(sp[0], ""), sid.get(v.get("screen"), ""),
                     v.get("screen", ""), e["pid"], e["skid"], e["power"], e["notes"],
                     d["name"] if d else "", d["udt"] if d else ""])
    fill_sheet(ws, rows, [14, 44, 18, 10, 30, 9, 10, 10, 44, 16, 11])

    # 4 P&ID Cross Reference
    ws = wb.create_sheet("P&ID Cross Reference")
    rows = [["Drawing No.", "Description", "Screen ID", "Screen Name", "Devices", "Covered?"]]
    for p in sorted(R["plan"], key=pid_sort):
        v = R["plan"][p]
        n = R["used"].get(p, 0)
        rows.append([p, R["sheets"].get(p, {}).get("title", ""), sid.get(v["screen"], ""), v["screen"], n,
                     "YES" if v["screen"] else ("NO" if n else "N/A")])
    fill_sheet(ws, rows, [12, 50, 10, 34, 9, 10])

    # 5 Trips (cause and effect by effect)
    ws = wb.create_sheet("Trips")
    rows = [["Effect Tag", "Effect Description", "P&ID", "Screen Name", "PLC Trip Tag", "No.", "Cause Tag",
             "Criterion", "Cause Description", "Action", "Timer", "Cause System"]]
    trip_by_base = collections.defaultdict(list)
    for d in devices:
        if d["udt"] in role("trip"):
            trip_by_base[untrip(d["name"])].append(d["name"])
    for e in R["ce"]["effects"]:
        trips = sorted({t for k in e["keys"] for t in trip_by_base.get(k, [])})
        scr = R["plan"].get(e["pid"], {}).get("screen", "")
        n = 0
        for c in R["ce"]["causes"]:
            a = c["acts"].get(e["col"])
            if not a:
                continue
            n += 1
            rows.append([e["tag"].replace("\n", " "), e["desc"], e["pid"], scr, ", ".join(trips), n, c["tag"],
                         c["crit"], c["desc"], a, c["timer"], c["system"]])
    fill_sheet(ws, rows, [16, 40, 9, 28, 24, 6, 16, 34, 44, 8, 8, 8])

    # 6 Setpoints (tag load: ranges and limits)
    ws = wb.create_sheet("Setpoints")
    rows = [["PLC Tag", "UDT", "Topic", "Screen Name", "Description", "Units", "EU Min (IO list)", "EU Max (IO list)",
             "EU Min (PLC)", "EU Max (PLC)", "LL (IO list)", "L (IO list)", "H (IO list)", "HH (IO list)",
             "LL (PLC)", "L (PLC)", "H (PLC)", "HH (PLC)", "C&E Criteria", "Check"]]
    crit = collections.defaultdict(list)
    for c in R["ce"]["causes"]:
        for k in c["keys"]:
            if c["crit"] and c["crit"] not in crit[R["canon"](k)]:
                crit[R["canon"](k)].append(c["crit"])
    for d in sorted(devices, key=lambda d: d["name"]):
        if d["udt"] not in role("analog") + role("pid"):
            continue
        r, t = d["rec"] or {}, d["plc"]
        chk = []
        if r.get("eumax") is not None and t.get("EUMax") is not None and (
                abs(r["eumax"] - t["EUMax"]) > 1e-6 or abs((r.get("eumin") or 0) - (t.get("EUMin") or 0)) > 1e-6):
            chk.append("range differs")
        if d["udt"] in role("analog") and not r:
            chk.append("not on IO list")
        rows.append([d["name"], d["udt"], f"[{d['topic']}]", d["screen"], d["desc"], r.get("units", ""),
                     r.get("eumin"), r.get("eumax"), t.get("EUMin"), t.get("EUMax"),
                     r.get("ll"), r.get("l"), r.get("h"), r.get("hh"),
                     t.get("LLLimit"), t.get("LLimit"), t.get("HLimit"), t.get("HHLimit"),
                     "; ".join(crit.get(R["canon"](d["key"]), [])), ", ".join(chk)])
    fill_sheet(ws, rows, [18, 8, 8, 28, 48, 9] + [10] * 12 + [46, 18])

    # 7 IO Modules
    if R["modules"]:
        ws = wb.create_sheet("IO Modules")
        rows = [["Screen Name", "Tag Folder", "PLC Tag", "UDT", "Topic", "Description"]]
        for m in sorted(R["modules"], key=lambda m: (m["topic"], m["name"])):
            rows.append([f"{m['topic']} IO", f"{m['topic']}Modules", m["name"], m["udt"], f"[{m['topic']}]", m["desc"]])
        fill_sheet(ws, rows, [14, 16, 24, 22, 8, 50])

    # 8 Exceptions
    ws = wb.create_sheet("Exceptions")
    rows = [["Item", "Tag", "Detail", "What To Do"]]
    for d in devices:
        if not d["screen"]:
            rows.append(["PLC device not placed", d["name"], f"{d['udt']} [{d['topic']}] {d['desc']}"
                         + (f" (P&ID {d['pid']} has no screen)" if d["pid"] else ""),
                         "Add it to Tag Overrides in screen_plan.xlsx, or give its P&ID a screen"])
    for d in devices:
        if d["screen"] and d["why"] in ("loop number", "equipment number in PLC description"):
            rows.append(["Placed by number only", d["name"], f"{d['screen']} ({d['pid']}); {d['desc']}",
                         "Confirm the screen"])
    for d in devices:
        sp = split_tag(untrip(d["name"]))
        near = R["num_idx"].get(sp[1], {}) if sp else {}
        if d["pid"] and near and d["why"].startswith(("IO list", "C&E")):
            best = max(near, key=near.get)
            if best != d["pid"] and near.get(d["pid"], 0) <= 3 and near[best] >= 9:
                rows.append(["P&ID differs from the rest of its loop", d["name"],
                             f"{d['why']} says {d['pid']}; the other {sp[1]} tags are on {best}", "Confirm. Use a Tag Override if the screen is wrong"])
    dev_keys = {d["key"] for d in devices} | {R["canon"](d["key"]) for d in devices}
    dev_nums = {(split_tag(d["key"]) or ("", "", ""))[1] + (split_tag(d["key"]) or ("", "", ""))[2]: d["name"]
                for d in devices if d["udt"] in role("motor") + role("valve") + role("output")}
    for r in R["io"]:
        if r["key"] in dev_keys or R["canon"](r["key"]) in dev_keys:
            continue
        sp = split_tag(r["key"])
        cover = dev_nums.get(sp[1] + sp[2]) if sp else None
        if cover and sp[0] in CARRIED:
            continue        # run status, start, speed: part of the motor or valve device
        rows.append(["IO list point with no PLC device", r["tag"], f"{r['desc']} ({r['pid']}, {r['rectype']} {r['iotype']})",
                     "Confirm it is carried inside another device or add it to the PLC"])
    for d in devices:
        if d.get("guess"):
            rows.append(["UDT guessed for an IO list point", d["name"], f"{d['udt']}: {d['guess']}",
                         "Confirm the UDT; change io_udt in hmibuild_config.json, or build again with the L5X"])
    for dt, n in R["unmapped"].most_common():
        rows.append(["PLC data type not mapped to a UDT", dt, f"{n} tags", "Add to udt_map in hmibuild_config.json if it is a device"])
    fill_sheet(ws, rows, [32, 20, 80, 60])

    # 9 Development Tracker
    ws = wb.create_sheet("Development Tracker")
    rows = [["Screen ID", "Screen Name", "Tag DB", "Screen Design", "Animation", "Faceplate", "Alarm Config",
             "Trend Config", "FAT", "SAT", "Owner"]]
    for s in R["std"] + list(screens.values()):
        rows.append([s["id"], s["name"]] + [""] * 9)
    fill_sheet(ws, rows, [10, 34] + [13] * 9)

    # 10 Sources
    ws = wb.create_sheet("Sources")
    rows = [["Source", "File", "Read"]]
    for p in R["plcs"]:
        rows.append(["PLC export", p["file"], f"{len(p['tags'])} controller tags, topic [{p['topic']}]"])
    if not R["plcs"]:
        rows.append(["PLC export", "(none)", "Devices are the IO list points, one each; UDT from the signal type"])
    rows.append(["IO list", os.path.basename(R["src"]["io"][0]) if R["src"]["io"] else "(none)", f"{len(R['io'])} points"])
    rows.append(["C&E", os.path.basename(R["src"]["ce"][0]) if R["src"]["ce"] else "(none)",
                 f"{len(R['ce']['causes'])} causes, {len(R['ce']['effects'])} effects"])
    for p in R["src"]["pdf"]:
        rows.append(["P&ID", os.path.basename(p), f"{len([s for s in R['sheets'].values() if s['page']])} sheets, "
                                                  f"{len(R['equipment'])} equipment title blocks"])
    rows.append(["Built by", f"{APP} {VERSION}", "No gateway backup was read"])
    fill_sheet(ws, rows, [14, 48, 60])
    wb.save(path)


def write_tags_json(path, R):
    folders = collections.OrderedDict()
    for s in R["screens"].values():
        for d in sorted(s["tags"], key=lambda d: d["name"]):
            folders.setdefault(s["folder"], []).append({
                "name": d["name"], "typeId": d["udt"], "tagType": "UdtInstance",
                "parameters": {"Topic": {"dataType": "String", "value": f"[{d['topic']}]"}}})
    doc = {"tags": [{"name": f, "tagType": "Folder", "tags": t} for f, t in folders.items() if t]}
    with open(path, "w", encoding="utf8") as f:
        json.dump(doc, f, indent=2)


# --------------------------------------------------------------------------
# upgrade / modification workbook: the gateway as it is today against the
# documents of the change
# --------------------------------------------------------------------------
def _simple(v):
    """A tag property as plain text; bindings are shown, not followed."""
    if isinstance(v, dict):
        if "value" in v:
            return _simple(v["value"])
        if "binding" in v:
            return str(v["binding"])
        return ""
    return "" if v is None else v


def read_gateway(path, log):
    """An Ignition gateway backup -> what the gateway holds today: tag
    instances, UDT definitions, device connections, projects and the tags each
    Vision window or Perspective view refers to. The backup is only read.
    User records, passwords and connection secrets are never read."""
    import gzip
    import sqlite3
    import zipfile
    gw = {"file": os.path.basename(path), "version": "", "timestamp": "", "edition": "", "name": "",
          "layout": "", "devices": [], "instances": [], "udts": [], "windows": [], "projects": [],
          "paths": set(), "notes": []}
    with zipfile.ZipFile(path) as z:
        files = z.namelist()
        if "backupinfo.xml" in files:
            try:
                r = ET.fromstring(z.read("backupinfo.xml"))
                gw["version"] = (r.findtext("version") or "").strip()
                gw["timestamp"] = (r.findtext("timestamp") or "").strip()
                gw["edition"] = (r.findtext("edition") or "").strip()
            except ET.ParseError:
                gw["notes"].append("backupinfo.xml could not be read")
        if "db_backup_sqlite.idb" in files and any(f.startswith("projects/") for f in files) \
                and not any(f.startswith("config/resources/") for f in files):
            gw["layout"] = "8.1 (configuration database)"
            with tempfile.TemporaryDirectory() as td:
                dbp = os.path.join(td, "config.idb")
                with open(dbp, "wb") as f:
                    f.write(z.read("db_backup_sqlite.idb"))
                db = sqlite3.connect(dbp)
                try:
                    _gateway_81(db, gw)
                finally:
                    db.close()
        elif any(f.startswith("config/resources/") for f in files):
            gw["layout"] = "8.3 (configuration files)"
            _gateway_83(z, files, gw)
        else:
            gw["notes"].append("The backup has neither a configuration database nor configuration files; "
                               "no tags could be read")
        gw["projects"] = sorted({f.split("/")[1] for f in files if f.startswith("projects/") and f.count("/") >= 2
                                 and f.split("/")[1]})
        inst_paths = {g["path"] for g in gw["instances"]}
        names_once = collections.Counter(g["name"] for g in gw["instances"])
        by_name = {g["name"]: g["path"] for g in gw["instances"] if names_once[g["name"]] == 1 and len(g["name"]) >= 5}
        tops = {p.split("/")[0] for p in gw["paths"] if "/" in p}
        # windows, templates and scripts have paths too; a reference to one of those is not a tag
        resources = {"/".join(f.split("/")[4:6]) for f in files if f.startswith("projects/") and f.count("/") >= 6}
        resources |= {"/".join(f.split("/")[3:5]) for f in files if f.startswith("projects/") and f.count("/") >= 5}
        token = re.compile(r"[A-Za-z0-9_][A-Za-z0-9_ .\-]*(?:/[A-Za-z0-9_][A-Za-z0-9_ .\-]*)+")
        word = re.compile(r"[A-Za-z][A-Za-z0-9]*(?:_[A-Za-z0-9]+)+")
        for f in files:
            m = re.match(r"projects/([^/]+)/com\.inductiveautomation\.(vision)/windows/(.+)/window\.bin$", f) or \
                re.match(r"projects/([^/]+)/com\.inductiveautomation\.(perspective)/views/(.+)/view\.json$", f)
            if not m:
                continue
            raw = z.read(f)
            try:
                raw = gzip.decompress(raw)
            except (OSError, EOFError):
                pass
            text = raw.decode("latin-1")
            tags, broken = set(), set()
            for t in set(token.findall(text)):
                parts = [x.strip() for x in t.split("/")]
                hit = next(("/".join(parts[:n]) for n in range(len(parts), 0, -1) if "/".join(parts[:n]) in inst_paths), None)
                if hit:
                    tags.add(hit)
                elif parts[0] in tops and "/".join(parts[:2]) not in gw["paths"] and "{" not in t \
                        and "/".join(parts[:2]) not in resources:
                    broken.add("/".join(parts[:2]))
            by_word = {by_name[w] for w in set(word.findall(text)) if w in by_name} - tags
            gw["windows"].append({"project": m.group(1), "kind": "Vision window" if m.group(2) == "vision" else "Perspective view",
                                  "path": m.group(3), "tags": sorted(tags), "by_name": sorted(by_word),
                                  "broken": sorted(broken)})
    gw["windows"].sort(key=lambda w: (w["project"], w["path"]))
    log(f"  {gw['file']}: Ignition {gw['version'] or '?'} {gw['edition']}, {len(gw['instances'])} tag instances, "
        f"{len(gw['udts'])} UDT definitions, {len(gw['devices'])} device connections, {len(gw['windows'])} windows")
    for n in gw["notes"]:
        log(f"  note: {n}")
    return gw


def _instance(gw, provider, path, cfg, overrides):
    params = {k: _simple(v) for k, v in (cfg.get("parameters") or {}).items()}
    words = dict(params, **overrides)
    desc = next((str(v) for k, v in words.items() if "desc" in k.lower() and v), "") or \
        str(_simple(cfg.get("documentation")) or _simple(cfg.get("tooltip")) or "")
    gw["instances"].append({"provider": provider, "path": path, "folder": path.rpartition("/")[0],
                            "name": path.rpartition("/")[2], "type": str(cfg.get("typeId") or ""),
                            "params": params, "overrides": overrides, "desc": desc,
                            "topic": str(next((v for k, v in params.items() if k.lower() in ("topic", "device", "plc")), ""))})


def _gateway_81(db, gw):
    import sqlite3

    def q(sql):
        try:
            return db.execute(sql).fetchall()
        except sqlite3.Error:
            return []
    r = q("select SYSTEMNAME from SYSPROPS")
    gw["name"] = str(r[0][0]) if r and r[0][0] else ""
    hosts = {}
    for table in [t[0] for t in q("select name from sqlite_master where type='table'") if t[0].upper().endswith("DRIVERSETTINGS")]:
        cols = [c[1].upper() for c in q(f'pragma table_info("{table}")')]
        if "DEVICESETTINGSID" in cols and "HOSTNAME" in cols:
            hosts.update({a: b for a, b in q(f'select DEVICESETTINGSID, HOSTNAME from "{table}"')})
    for i, name, typ, en in q("select DEVICESETTINGS_ID, NAME, TYPE, ENABLED from DEVICESETTINGS"):
        gw["devices"].append({"name": name, "type": typ, "enabled": bool(en), "host": hosts.get(i, "")})
    providers = dict(q("select TAGPROVIDERSETTINGS_ID, NAME from TAGPROVIDERSETTINGS"))
    node, kids = {}, collections.defaultdict(list)
    for i, prov, parent, cfg, name in q("select ID, PROVIDERID, FOLDERID, CFG, NAME from TAGCONFIG"):
        try:
            c = json.loads(cfg) if cfg else {}
        except ValueError:
            c = {}
        node[i] = (prov, parent, c, name or c.get("name") or "")
        kids[parent].append(i)

    def chain(i):
        out = []
        while i in node and len(out) < 60:
            out.append(i)
            i = node[i][1]
        return out[::-1]
    for i, (prov, parent, c, name) in node.items():
        if prov not in providers:
            continue                    # the gateway's own system tags
        ids = chain(i)
        kinds = [node[x][2].get("tagType") for x in ids[:-1]]
        path = "/".join(node[x][3] for x in ids if node[x][3])
        if c.get("tagType") == "UdtType":
            gw["udts"].append({"name": path, "members": len(kids.get(i, [])),
                               "params": sorted((c.get("parameters") or {}))})
        elif "UdtType" in kinds or "UdtInstance" in kinds:
            continue                    # a member of a definition or of another instance
        elif c.get("tagType") == "UdtInstance":
            over = {node[k][3]: _simple(node[k][2]) for k in kids.get(i, [])
                    if not node[k][2].get("tagType") and "value" in node[k][2]}
            _instance(gw, providers[prov], path, c, over)
            gw["paths"].add(path)
        elif path:
            gw["paths"].add(path)


def _gateway_83(z, files, gw):
    """Ignition 8.3 keeps the configuration as files. Written from the documented
    layout; not yet tried on a real 8.3 backup."""
    base = "config/resources/core/ignition/tag-definition/"

    def walk(nodes, provider, folder, in_type):
        for n in nodes if isinstance(nodes, list) else [nodes]:
            if not isinstance(n, dict):
                continue
            name, kind = n.get("name", ""), n.get("tagType")
            path = (folder + "/" + name).strip("/") if name else folder
            if kind == "UdtType":
                gw["udts"].append({"name": path.replace("_types_/", "", 1), "members": len(n.get("tags", [])),
                                   "params": sorted(n.get("parameters") or {})})
                continue
            if kind == "UdtInstance" and not in_type:
                over = {t.get("name", ""): _simple(t) for t in n.get("tags", []) if isinstance(t, dict) and "value" in t}
                _instance(gw, provider, path, n, over)
                gw["paths"].add(path)
                continue
            if path and not in_type:
                gw["paths"].add(path)
            if "tags" in n:
                walk(n["tags"], provider, path, in_type or name == "_types_")
    for f in files:
        if f.startswith(base) and f.endswith((".json",)) and f.rsplit("/", 1)[-1] in ("tags.json", "udts.json"):
            rest = f[len(base):].split("/")
            try:
                walk(json.loads(z.read(f).decode("utf8")), rest[0], "/".join(rest[1:-1]),
                     f.endswith("udts.json"))
            except ValueError:
                gw["notes"].append(f"could not read {f}")
        m = re.match(r"config/resources/core/com\.inductiveautomation\.opcua/device/([^/]+)/config\.json$", f)
        if m:
            try:
                c = json.loads(z.read(f).decode("utf8"))
            except ValueError:
                c = {}
            gw["devices"].append({"name": m.group(1), "type": str(c.get("type") or c.get("driver") or ""),
                                  "enabled": c.get("enabled", True) is not False,
                                  "host": str((c.get("settings") or {}).get("hostname") or c.get("hostname") or "")})
    gw["notes"].append("Ignition 8.3 backup: this layout has not been tried on a real backup yet; check the counts")


UPGRADE_INPUTS = {          # the columns people type in; kept from the previous workbook, matched on the key column
    "IO Changes": ("Tag", ["Status", "Notes"]),
    "HMI Tag Map": ("Tag", ["Status", "Notes"]),
    "HMI Graphics": ("Window", ["Status", "Notes"]),
    "Gateway Findings": ("Finding", ["Status", "Notes"]),
    "Task List": ("Task", ["Owner", "Est Hrs", "Start", "Finish", "Status", "Notes"]),
    "Open Questions": ("Question", ["Answer", "Status"]),
    "Checkout": ("Tag", ["Simulated", "PLC Reads", "HMI Reads", "Pass / Fail", "By", "Date", "Notes"]),
}


def read_inputs(path):
    """What people typed into the previous upgrade workbook: {sheet: {key: {column: value}}}"""
    import openpyxl
    if not os.path.exists(path):
        return {}
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception:
        return {}
    out = {}
    for sheet, (keycol, cols) in UPGRADE_INPUTS.items():
        if sheet not in wb.sheetnames:
            continue
        rows = list(wb[sheet].iter_rows(values_only=True))
        if not rows or keycol not in rows[0]:
            continue
        hdr = list(rows[0])
        k = hdr.index(keycol)
        for r in rows[1:]:
            vals = {c: r[hdr.index(c)] for c in cols if c in hdr and r[hdr.index(c)] not in (None, "")}
            if r[k] not in (None, "") and vals:
                out.setdefault(sheet, {})[str(r[k])] = vals
    wb.close()
    return out


def upgrade(folder, log=None, use_ocr=True):
    """Builds <project>_Upgrade_Workbook.xlsx: what has to change in the HMI
    to get from the gateway backup to the documents in the folder."""
    warnings.simplefilter("ignore")
    log = log or Log()
    if not str(folder or "").strip() or not os.path.isdir(folder):
        raise RuntimeError(f"Folder not found: {folder or '(none given)'}")
    folder = os.path.abspath(folder)
    log(f"{APP} {VERSION}  -  upgrade / modification workbook")
    log(f"Folder: {folder}")
    backups = sorted((os.path.join(folder, fn) for fn in os.listdir(folder) if fn.lower().endswith(".gwbk")),
                     key=os.path.getmtime, reverse=True)
    if not backups:
        raise RuntimeError("No .gwbk file found in the folder. The gateway backup is required for an upgrade workbook.")
    if len(backups) > 1:
        log(f"  {len(backups)} gateway backups in the folder; the newest is used: {os.path.basename(backups[0])}")
    log("Reading the gateway backup")
    gw = read_gateway(backups[0], log)
    R = build(folder, log, use_ocr, gateway=gw)
    cfg, canon, devices, io = R["cfg"], R["canon"], R["devices"], R["io"]
    role = lambda r: tuple(cfg["udt_roles"].get(r, []))
    untrip = lambda n: key(re.sub(cfg["trip_suffix"], "", n, flags=re.I))

    # ---- the points the documents call for ---------------------------------
    new = collections.OrderedDict()
    for d in devices:
        r = d["rec"] or {}
        new[canon(d["key"])] = {"tag": d["name"], "udt": d["udt"], "topic": f"[{d['topic']}]", "desc": d["desc"],
                                "pid": d["pid"], "signal": r.get("iotype", ""), "in_plc": True, "on_io": bool(r),
                                "range": _range(r, d["plc"]), "screen": d["screen"], "inst": r.get("tag", "")}
    for m in R["modules"]:              # IO modules are tags in the gateway too
        new[canon(key(m["name"]))] = {"tag": m["name"], "udt": m["udt"], "topic": f"[{m['topic']}]", "desc": m["desc"],
                                      "pid": "", "signal": "", "in_plc": True, "on_io": False, "range": "",
                                      "screen": f"{m['topic']} IO", "inst": ""}
    dev_nums = {(split_tag(d["key"]) or ("", "", ""))[1] + (split_tag(d["key"]) or ("", "", ""))[2]
                for d in devices if d["udt"] in role("motor") + role("valve") + role("output")}
    carried = 0
    for r in io:
        k = canon(r["key"])
        if k in new:
            continue
        sp = split_tag(r["key"])
        if sp and sp[0] in CARRIED and sp[1] + sp[2] in dev_nums:
            carried += 1
            continue
        new[k] = {"tag": r["tag"], "udt": "", "topic": f"[{r['system']}]" if r["system"] else "", "desc": r["desc"],
                  "pid": r["pid"], "signal": r["iotype"], "in_plc": False, "on_io": True, "range": _range(r, {}),
                  "screen": R["plan"].get(r["pid"], {}).get("screen", ""), "inst": r["tag"]}

    # ---- the gateway's device tags ------------------------------------------
    udt_names = set(cfg["udt_map"].values())
    by_key, dup = {}, collections.defaultdict(list)
    for g in gw["instances"]:
        k = canon(key(g["name"]))
        g["device"] = bool(split_tag(untrip(g["name"])) or k in new or g["type"] in udt_names)
        dup[k].append(g)
        by_key.setdefault(k, g)
    win_of = collections.defaultdict(list)
    for w in gw["windows"]:
        for t in w["tags"] + w["by_name"]:
            win_of[t].append(w["path"])
    topics_new = {p["topic"] for p in R["plcs"]}
    have_plc, have_io = bool(R["plcs"]), bool(io)

    # where would a new tag go: the folder and window its neighbours use today
    folder_by_pid, win_by_folder = collections.defaultdict(collections.Counter), collections.defaultdict(collections.Counter)
    folder_by_num = collections.defaultdict(collections.Counter)
    for k, pnt in new.items():
        g = by_key.get(k)
        if g:
            if pnt["pid"]:
                folder_by_pid[pnt["pid"]][g["folder"]] += 1
            sp = split_tag(k)
            if sp:
                folder_by_num[sp[1]][g["folder"]] += 1
    for g in gw["instances"]:
        for wn in win_of.get(g["path"], []):
            win_by_folder[g["folder"]][wn] += 1

    def home(k, pnt):
        sp = split_tag(k)
        c = folder_by_pid.get(pnt["pid"]) or (folder_by_num.get(sp[1]) if sp else None)
        f = c.most_common(1)[0][0] if c else ""
        w = win_by_folder[f].most_common(1)[0][0] if f and win_by_folder.get(f) else ""
        return f, w

    changes = []            # one per point: the row both IO Changes and HMI Tag Map are written from
    for k, pnt in new.items():
        g = by_key.get(k)
        row = dict(pnt, key=k, today=g["path"] if g else "", udt_today=g["type"] if g else "",
                   windows=sorted(set(win_of.get(g["path"], []))) if g else [], desc_today=g["desc"] if g else "")
        if g:
            diff = []
            if pnt["udt"] and g["type"] != pnt["udt"]:
                diff.append(f"UDT is {g['type']} today, the PLC data type calls for {pnt['udt']}")
            if pnt["topic"] and g["topic"] and "{" not in g["topic"] and g["topic"].strip("[]") != pnt["topic"].strip("[]") \
                    and pnt["in_plc"]:
                diff.append(f"Topic is {g['topic']} today, the tag is in {pnt['topic']}")
            row.update(cat="Modify" if diff else "No change", why="; ".join(diff),
                       plc="None" if pnt["in_plc"] or not have_plc else "On the IO list but not in the PLC export",
                       hmi="; ".join(diff) if diff else "None", after=g["path"], folder=g["folder"],
                       window=", ".join(row["windows"][:3]))
        else:
            f, w = home(k, pnt)
            name = pnt["tag"] if pnt["in_plc"] else re.sub(r"[^A-Za-z0-9]+", "_", pnt["tag"]).strip("_")
            cat = "HMI only" if pnt["in_plc"] else "New"
            row.update(cat=cat, why="In the PLC export, not in the gateway" if pnt["in_plc"] else
                       ("On the IO list, not in the PLC export or the gateway" if have_plc else
                        "On the IO list, not in the gateway"),
                       plc="None (already in the PLC export)" if pnt["in_plc"] else "Add to the PLC program",
                       hmi=f"Add {pnt['udt'] or 'tag'} instance" + (f" in folder {f}" if f else "")
                           + (f"; show on {w}" if w else "; choose a window"),
                       after=(f + "/" if f else "") + name, folder=f, window=w)
        changes.append(row)
    for k, gs in dup.items():
        g = gs[0]
        if k in new or not g["device"]:
            continue
        compared = (have_plc and (not g["topic"] or "{" in g["topic"] or g["topic"].strip("[]") in topics_new)) \
            or (not have_plc and have_io)
        basis = "the PLC export" if have_plc else "the IO list"
        row = {"key": k, "tag": g["name"], "udt": g["type"], "topic": g["topic"], "desc": g["desc"], "pid": "",
               "signal": "", "in_plc": False, "on_io": False, "range": "", "screen": "", "inst": "", "today": g["path"],
               "udt_today": g["type"], "windows": sorted(set(win_of.get(g["path"], []))), "desc_today": g["desc"],
               "after": "", "folder": g["folder"], "window": ", ".join(sorted(set(win_of.get(g["path"], [])))[:3])}
        if compared:
            row.update(cat="Demo", why=f"In the gateway, not in {basis}", plc="Confirm it is removed from the PLC",
                       hmi="Delete the tag" + (f"; remove from {len(row['windows'])} window(s)" if row["windows"] else ""))
        else:
            row.update(cat="Not compared", why="Its controller or source list is not in this folder" if have_plc
                       else "No PLC export or IO list to compare against", plc="", hmi="", after=g["path"])
        changes.append(row)
    order = ["New", "HMI only", "Modify", "Demo", "No change", "Not compared"]
    changes.sort(key=lambda r: (order.index(r["cat"]), pid_sort(r["pid"]), r["tag"]))
    count = collections.Counter(r["cat"] for r in changes)

    # ---- findings -----------------------------------------------------------
    defined = {u["name"] for u in gw["udts"]}
    findings = []

    def find(text, evidence, effect, ask=""):
        findings.append((text, evidence, effect, ask))
    need = collections.Counter(r["udt"] for r in changes if r["cat"] in ("New", "HMI only", "Modify") and r["udt"])
    for u, n in sorted(need.items()):
        if u not in defined:
            find(f"UDT '{u}' is not defined in the gateway", f"{n} tag(s) to add or change need it",
                 "Import or build the UDT before adding the tags", f"Is '{u}' the right UDT name for this gateway?")
    used_types = collections.Counter(g["type"] for g in gw["instances"])
    for u, n in sorted(used_types.items()):
        if u and u not in defined:
            find(f"Tags use UDT '{u}' but the backup holds no definition of it", f"{n} instance(s)",
                 "These tags are broken in the gateway today")
    for k, gs in sorted(dup.items()):
        if len(gs) > 1 and gs[0]["device"]:
            find(f"Tag {gs[0]['name']} exists {len(gs)} times", "; ".join(g["path"] for g in gs),
                 "Decide which one stays; windows may point at either")
    dev_names = {d["name"] for d in gw["devices"]}
    bad_topic = collections.Counter(g["topic"] for g in gw["instances"]
                                    if g["topic"] and "{" not in g["topic"] and g["topic"].strip("[]") not in dev_names)
    for t, n in sorted(bad_topic.items()):
        if dev_names:
            find(f"{n} tag(s) point at device {t}, which is not a device connection in the gateway",
                 "Device connections: " + ", ".join(sorted(dev_names)), "These tags cannot read")
    for d in gw["devices"]:
        if not d["enabled"]:
            find(f"Device connection {d['name']} is disabled", d["type"], "Tags on it do not update")
    for t in sorted(topics_new - dev_names) if gw["devices"] else []:
        find(f"The PLC export is for [{t}] but the gateway has no device connection of that name",
             "Device connections: " + ", ".join(sorted(dev_names)), "Add the device connection, or set its topic in the config file",
             f"Is [{t}] a new controller, or does it go by another name in the gateway?")
    broken = collections.defaultdict(list)
    for w in gw["windows"]:
        for b in w["broken"]:
            broken[b].append(w["path"])
    for b, ws in sorted(broken.items()):
        find(f"Window text refers to '{b}', which is not a tag in the gateway", ", ".join(sorted(set(ws))[:6]),
             "Possibly a binding to a deleted or renamed tag; check the window")
    unshown = [g for g in gw["instances"] if g["device"] and not win_of.get(g["path"])]
    if unshown and gw["windows"]:
        find(f"{len(unshown)} device tag(s) are not referred to by any window", ", ".join(g["name"] for g in unshown[:12])
             + (" ..." if len(unshown) > 12 else ""), "Shown through an indirect binding, or not shown at all")
    if count["Demo"]:
        find(f"{count['Demo']} gateway tag(s) are not in {'the PLC export' if have_plc else 'the IO list'}",
             "Category Demo on IO Changes", "Each is deleted from the HMI only after it is confirmed removed",
             "Are all the Demo tags really being removed?")
    if carried:
        find(f"{carried} IO list point(s) were taken as part of a motor or valve device and not listed", "Run status, "
             "start, speed and limit switch points whose number matches a motor, valve or output device", "None")
    if not have_plc:
        find("No PLC export in the folder", "The comparison is IO list against gateway only",
             "HMI only and Modify cannot be told from New without the L5X")
    R.update(gateway=gw, changes=changes, findings=findings, count=count, win_of=win_of)
    project = R["project"] if have_plc else (gw["name"] or R["project"])
    xl = os.path.join(folder, "hmi_build", f"{project}_Upgrade_Workbook.xlsx")
    kept = read_inputs(xl)
    write_upgrade_workbook(xl, R, kept, backups[0])
    log("Comparison: " + ",  ".join(f"{count[c]} {c}" for c in order if count[c]))
    log(f"Findings: {len(findings)}")
    if kept:
        log(f"Carried over from the previous workbook: {sum(len(v) for v in kept.values())} filled-in rows")
    log(f"Workbook: {xl}")
    R["workbook"] = xl
    return R


def _range(rec, plc):
    lo = rec.get("eumin") if rec.get("eumin") is not None else plc.get("EUMin")
    hi = rec.get("eumax") if rec.get("eumax") is not None else plc.get("EUMax")
    if lo is None and hi is None:
        return ""
    return f"{lo:g} to {hi:g} {rec.get('units', '')}".strip() if lo is not None and hi is not None else ""


def write_upgrade_workbook(path, R, kept, backup):
    import openpyxl
    from openpyxl.styles import PatternFill
    gw, changes, count = R["gateway"], R["changes"], R["count"]
    wb = openpyxl.Workbook()
    yellow = PatternFill("solid", fgColor="FFF2CC")
    lost = []

    def sheet(title, rows, widths, wrap=(), first=False):
        ws = wb.active if first else wb.create_sheet(title)
        ws.title = title
        fill_sheet(ws, rows, widths, wrap_cols=wrap)
        if title in UPGRADE_INPUTS:
            keycol, cols = UPGRADE_INPUTS[title]
            hdr, old = rows[0], dict(kept.get(title, {}))
            for ri, r in enumerate(rows[1:], start=2):
                was = old.pop(str(r[hdr.index(keycol)]), {})
                for c in cols:
                    cell = ws.cell(row=ri, column=hdr.index(c) + 1)
                    cell.fill = yellow
                    if c in was:
                        cell.value = was[c]
            lost.extend((title, k, v) for k, v in old.items())
        return ws
    letter = {"New": "N", "HMI only": "S", "Modify": "C", "Demo": "D", "No change": "H", "Not compared": "X"}
    seq = collections.Counter()
    for r in changes:
        seq[r["cat"]] += 1
        r["item"] = f"{letter[r['cat']]}{seq[r['cat']]}"
    act = {"New": "Add", "HMI only": "Add", "Modify": "Modify", "Demo": "Delete", "No change": "Keep", "Not compared": "Keep"}
    live = [r for r in changes if r["cat"] in ("New", "HMI only", "Modify", "Demo")]

    # 1 Summary
    plcs = ", ".join(f"{p['controller']} [{p['topic']}]" for p in R["plcs"]) or "(no L5X in the folder)"
    rows = [["Item", "Value"],
            ["Gateway", gw["name"]], ["Ignition version", f"{gw['version']} {gw['edition']}".strip()],
            ["Backup file", gw["file"]], ["Backup taken", gw["timestamp"]], ["Backup layout", gw["layout"]],
            ["Projects", ", ".join(gw["projects"])],
            ["Device connections", ", ".join(d["name"] for d in gw["devices"])],
            ["PLC exports", plcs],
            ["IO list", os.path.basename(R["src"]["io"][0]) if R["src"]["io"] else "(none)"],
            ["P&ID", ", ".join(os.path.basename(p) for p in R["src"]["pdf"]) or "(none)"],
            ["", ""], ["Tags in the gateway today", len(gw["instances"])],
            ["Points the documents call for", sum(1 for r in changes if r["cat"] not in ("Demo", "Not compared"))]]
    meaning = {"New": "On the IO list, not in the PLC or the gateway: PLC and HMI work",
               "HMI only": "Already in the PLC export, not in the gateway: add tag and display",
               "Modify": "In both, but the UDT or topic differs",
               "Demo": "In the gateway, not in the documents: remove after confirming",
               "No change": "In both and the same", "Not compared": "Gateway tag whose source is not in the folder"}
    rows += [[f"{c}  ({meaning[c]})", count[c]] for c in meaning]
    rows += [["Note", n] for n in gw["notes"]]
    rows += [["", ""], ["Gateway findings", len(R["findings"])], ["Built by", f"{APP} {VERSION}"],
             ["Yellow cells", "are yours to fill in; they are kept when the workbook is built again"]]
    sheet("Summary", rows, [70, 70], first=True)

    # 2 IO Changes
    rows = [["Item", "Category", "Tag", "Existing Tag", "New Tag", "Service / Description", "P&ID", "Signal", "Range",
             "PLC Work", "HMI Work", "Source", "Status", "Notes", "Ignition Tag Today", "Ignition Tag After", "UDT"]]
    for r in changes:
        src = [x for x, on in (("PLC export", r["in_plc"]), ("IO list", r["on_io"]), ("Gateway", bool(r["today"]))) if on]
        rows.append([r["item"], r["cat"], r["tag"], r["tag"] if r["today"] else "", "" if r["cat"] == "Demo" else r["tag"],
                     r["desc"] or r["desc_today"], r["pid"], r["signal"], r["range"], r["plc"], r["hmi"], ", ".join(src),
                     "", "", r["today"], r["after"], r["udt"] or r["udt_today"]])
    sheet("IO Changes", rows, [7, 12, 18, 18, 18, 46, 9, 8, 18, 30, 46, 22, 12, 30, 40, 40, 14])

    # 3 HMI Tag Map
    rows = [["#", "Action", "Tag", "Ignition Tag Today", "Tag After", "UDT Type", "Range", "Description Today", "Window",
             "Other Windows", "Reason", "Status", "Notes"]]
    for n, r in enumerate(changes, start=1):
        rows.append([f"M{n}", act[r["cat"]], r["tag"], r["today"], r["after"], r["udt"] or r["udt_today"], r["range"],
                     r["desc_today"], r["window"], ", ".join(r["windows"][3:]), r["why"], "", ""])
    sheet("HMI Tag Map", rows, [7, 9, 18, 40, 40, 14, 18, 40, 44, 30, 50, 12, 30])

    # 4 HMI Graphics: the work, window by window
    by_win = collections.defaultdict(lambda: collections.defaultdict(list))
    for r in live:
        for w in ([x.strip() for x in r["window"].split(",") if x.strip()] or ["(no window chosen)"]):
            by_win[w][act[r["cat"]]].append(r["tag"])
    rows = [["Item", "Window", "Change", "Tags Involved", "P&ID", "Status", "Notes"]]
    for n, w in enumerate(sorted(by_win), start=1):
        what = by_win[w]
        pids = sorted({r["pid"] for r in live if r["pid"] and (w in r["window"] or (w.startswith("(") and not r["window"]))},
                      key=pid_sort)
        rows.append([f"G{n}", w, "; ".join(f"{a} {len(what[a])}" for a in ("Add", "Modify", "Delete") if what[a]),
                     "; ".join(f"{a}: {', '.join(what[a])}" for a in ("Add", "Modify", "Delete") if what[a]),
                     ", ".join(pids), "", ""])
    sheet("HMI Graphics", rows, [7, 50, 24, 90, 18, 12, 30], wrap=(4,))

    # 5 Gateway Findings
    rows = [["#", "Finding", "Evidence in the Backup", "Effect on the Project", "Status", "Notes"]]
    rows += [[f"F{n}", f[0], f[1], f[2], "", ""] for n, f in enumerate(R["findings"], start=1)]
    sheet("Gateway Findings", rows, [6, 70, 70, 60, 12, 30], wrap=(2, 3, 4))

    # 6 Task List
    rows = [["Task", "Phase", "Description", "Depends On", "Owner", "Est Hrs", "Start", "Finish", "Status", "Notes"]]
    tasks = [("0 Kickoff", "Answer the open questions", True),
             ("1 Baseline", "Restore the backup on a test gateway and confirm it matches the plant", True),
             ("2 PLC", f"Add {count['New']} new point(s) to the PLC program", count["New"]),
             ("3 HMI", "Import or build the missing UDT definitions",
              any("is not defined in the gateway" in f[0] for f in R["findings"])),
             ("3 HMI", f"Add {count['New'] + count['HMI only']} tag instance(s)", count["New"] + count["HMI only"]),
             ("3 HMI", f"Modify {count['Modify']} tag(s)", count["Modify"]),
             ("3 HMI", f"Delete {count['Demo']} tag(s) once confirmed removed", count["Demo"]),
             ("3 HMI", f"Change {len(by_win)} window(s) (see HMI Graphics)", len(by_win)),
             ("5 Commissioning", f"Check out {len(live)} point(s) (see Checkout)", len(live)),
             ("6 Closeout", "Take a new gateway backup and file it with this workbook", True)]
    for n, (ph, text, on) in enumerate([t for t in tasks if t[2]], start=1):
        rows.append([f"T{n}", ph, text, "", "", "", "", "", "", ""])
    sheet("Task List", rows, [7, 16, 70, 12, 14, 9, 12, 12, 12, 30])

    # 7 Open Questions
    rows = [["Q", "Priority", "Question", "Why It Matters", "Evidence", "Answer", "Status"]]
    qs = [f for f in R["findings"] if f[3]]
    rows += [[f"Q{n}", "A", f[3], f[2], f[0], "", ""] for n, f in enumerate(qs, start=1)]
    sheet("Open Questions", rows, [6, 9, 70, 50, 60, 40, 12], wrap=(3, 4, 5))

    # 8 Checkout
    rows = [["Item", "Tag", "Signal", "Check", "Simulated", "PLC Reads", "HMI Reads", "Pass / Fail", "By", "Date", "Notes"]]
    check = {"New": "Simulate at the field device; value and alarms on the HMI",
             "HMI only": "Compare the HMI value with the PLC value; alarms; faceplate opens",
             "Modify": "Faceplate and values correct after the change", "Demo": "Gone from the HMI; no broken bindings left"}
    rows += [[r["item"], r["tag"], r["signal"], check[r["cat"]], "", "", "", "", "", "", ""] for r in live]
    sheet("Checkout", rows, [7, 18, 8, 60, 12, 12, 12, 11, 10, 12, 30])

    # 9 Gateway Tags
    rows = [["Tag Path", "Folder", "Name", "UDT", "Topic", "Description", "Windows", "Compared"]]
    for g in sorted(gw["instances"], key=lambda g: g["path"]):
        rows.append([g["path"], g["folder"], g["name"], g["type"], g["topic"], g["desc"],
                     ", ".join(sorted(set(R["win_of"].get(g["path"], [])))), "yes" if g.get("device") else "no"])
    sheet("Gateway Tags", rows, [46, 30, 20, 26, 10, 44, 60, 10])

    # 10 Gateway UDTs
    used = collections.Counter(g["type"] for g in gw["instances"])
    rows = [["UDT", "Members", "Parameters", "Instances"]]
    rows += [[u["name"], u["members"], ", ".join(u["params"]), used.get(u["name"], 0)]
             for u in sorted(gw["udts"], key=lambda u: u["name"])]
    sheet("Gateway UDTs", rows, [46, 10, 40, 10])

    # 11 Gateway Windows
    rows = [["Project", "Kind", "Window", "Device Tags", "Tags", "To Add", "To Modify", "To Delete"]]
    for w in gw["windows"]:
        what = by_win.get(w["path"], {})
        tags = sorted(set(w["tags"] + w["by_name"]))
        rows.append([w["project"], w["kind"], w["path"], len(tags), ", ".join(t.rpartition("/")[2] for t in tags),
                     len(what.get("Add", [])) or "", len(what.get("Modify", [])) or "", len(what.get("Delete", [])) or ""])
    sheet("Gateway Windows", rows, [16, 16, 50, 11, 90, 9, 10, 10], wrap=(5,))

    # 12 Gateway Devices
    rows = [["Device Connection", "Driver", "Address", "Enabled"]]
    rows += [[d["name"], d["type"], d["host"], "yes" if d["enabled"] else "NO"] for d in gw["devices"]]
    sheet("Gateway Devices", rows, [24, 30, 24, 10])

    # 13 Documents
    rows = [["Document", "File", "Date", "Size (bytes)", "Read"]]

    def doc(kind, p, read):
        st = os.stat(p)
        rows.append([kind, os.path.basename(p), time.strftime("%Y-%m-%d %H:%M", time.localtime(st.st_mtime)), st.st_size, read])
    doc("Gateway backup", backup, f"{len(gw['instances'])} tag instances, {len(gw['windows'])} windows")
    for p, f in zip(R["plcs"], R["src"]["l5x"]):
        doc("PLC export", f, f"{len(p['tags'])} controller tags, topic [{p['topic']}]")
    if R["src"]["io"]:
        doc("IO list", R["src"]["io"][0], f"{len(R['io'])} points")
    if R["src"]["ce"]:
        doc("C&E", R["src"]["ce"][0], f"{len(R['ce']['causes'])} causes, {len(R['ce']['effects'])} effects")
    for p in R["src"]["pdf"]:
        doc("P&ID", p, f"{len([s for s in R['sheets'].values() if s['page']])} sheets")
    sheet("Documents", rows, [18, 54, 18, 14, 50])

    if lost:                # typed against rows that no longer exist: never thrown away
        rows = [["Sheet", "Row", "What Was Typed"]]
        rows += [[t, k, "; ".join(f"{c}: {v}" for c, v in vals.items())] for t, k, vals in lost]
        sheet("Carried Over, No Row", rows, [20, 40, 90])
    wb.save(path)


# --------------------------------------------------------------------------
# one run, with the log kept on disk
# --------------------------------------------------------------------------
def run(folder, sink=None, use_ocr=True, mode="new"):
    """build() - or upgrade() when mode is "upgrade" - with every log line also
    written to hmi_build/hmidevbook.log.
    Nothing is raised: a failure is logged as 'STOPPED: ...' (traceback in the
    log file) and None is returned."""
    sink = sink or say_console
    folder = str(folder or "").strip().strip('"')
    logf = None
    if folder and os.path.isdir(folder):
        try:
            os.makedirs(os.path.join(folder, "hmi_build"), exist_ok=True)
            logf = open(os.path.join(folder, "hmi_build", LOG_NAME), "w", encoding="utf8")
            logf.write(time.strftime("%Y-%m-%d %H:%M:%S") + "\n")
        except OSError:
            logf = None

    def tee(s, to_sink=True):
        if logf:
            try:
                logf.write(s + "\n")
                logf.flush()
            except OSError:
                pass
        if to_sink:
            sink(s)
    result = None
    try:
        result = (upgrade if mode == "upgrade" else build)(folder, Log(tee), use_ocr)
        tee("Done.")
    except PermissionError as e:
        tee(f"STOPPED: cannot write {e.filename or 'a file'}. If it is open in Excel, close it and build again.")
        tee(traceback.format_exc(), to_sink=False)
    except Exception as e:              # shown to the user, nothing hidden
        tee(f"STOPPED: {e}" if str(e) else f"STOPPED: {type(e).__name__}")
        tee(traceback.format_exc(), to_sink=False)
    finally:
        if logf:
            logf.close()
    return result


def sources_line(folder, mode="new"):
    """One line saying which sources are in the folder."""
    folder = str(folder or "").strip().strip('"')
    if not folder:
        return "Pick the folder that holds the L5X, IO list, C&E and P&ID."
    if not os.path.isdir(folder):
        return "Folder not found."
    try:
        f = discover(folder, None, load_config(folder))
    except Exception as e:
        return f"Could not read the folder: {e}"
    n = len(f["l5x"])
    first = [f"{n} L5X" if n else ("no L5X (devices will come from the IO list)" if f["io"] else
                                   "no L5X and no IO list (one is needed)")]
    if mode == "upgrade":
        first = [f"gateway backup ({os.path.basename(f['gwbk'][0])})" if f["gwbk"] else "no gateway backup .gwbk (required)",
                 f"{n} L5X" if n else "no L5X"]
    return "Found:  " + ",   ".join(first + [
        f"IO list ({os.path.basename(f['io'][0])})" if f["io"] else "no IO list",
        f"C&E ({os.path.basename(f['ce'][0])})" if f["ce"] else "no C&E",
        f"P&ID ({', '.join(os.path.basename(p) for p in f['pdf'])})" if f["pdf"] else "no P&ID"])


# --------------------------------------------------------------------------
# window
# --------------------------------------------------------------------------
def make_window():
    """Builds the window and returns (root, ui). ui holds the widgets, so the
    self-test can drive the window without a person."""
    import queue
    import threading
    import tkinter as tk
    from tkinter import filedialog, scrolledtext, ttk
    root = tk.Tk()
    root.title(f"{APP} {VERSION}")
    root.geometry("900x580")
    root.minsize(680, 400)
    q = queue.Queue()                   # worker thread -> window; tkinter is touched by one thread only
    state = {"busy": False}
    nb = ttk.Notebook(root)
    nb.pack(fill="x", padx=10, pady=(10, 6))
    txt = scrolledtext.ScrolledText(root, height=20, font=("Consolas", 10), state="disabled")
    txt.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    tabs = {}

    def show(s):
        txt.config(state="normal")
        txt.insert("end", s + "\n")
        txt.see("end")
        txt.config(state="disabled")

    def set_buttons():
        for t in tabs.values():
            p = t["paths"]()
            for k, b in t["open"].items():
                ok = not state["busy"] and bool(p.get(k)) and os.path.exists(p[k])
                b.config(state="normal" if ok else "disabled")
            t["build"].config(state="disabled" if state["busy"] else "normal")

    def make_tab(mode, title, prompt, build_text, opens):
        frame = tk.Frame(nb)
        nb.add(frame, text=f"  {title}  ")
        t = {"mode": mode, "result": None, "folder": "", "pending": None, "open": {}}
        tabs[mode] = t
        tk.Label(frame, text=prompt).pack(anchor="w", padx=8, pady=(8, 0))
        row = tk.Frame(frame)
        row.pack(fill="x", padx=8)
        var = tk.StringVar()
        entry = tk.Entry(row, textvariable=var)
        entry.pack(side="left", fill="x", expand=True)

        def browse():
            d = filedialog.askdirectory(initialdir=var.get() if os.path.isdir(var.get()) else None)
            if d:
                var.set(os.path.normpath(d))
        tk.Button(row, text="Browse", width=10, command=browse).pack(side="left", padx=(6, 0))
        found = tk.Label(frame, text=sources_line("", mode), anchor="w", justify="left", fg="#444444")
        found.pack(fill="x", padx=8, pady=(4, 0))

        def refresh_found():
            t["pending"] = None
            found.config(text=sources_line(var.get(), mode))

        def folder_changed(*_):
            if t["pending"]:
                root.after_cancel(t["pending"])
            t["pending"] = root.after(400, refresh_found)
        var.trace_add("write", folder_changed)

        def paths():
            r, out = t["result"] or {}, os.path.join(t["folder"], "hmi_build") if t["folder"] else ""
            return {"workbook": r.get("workbook"), "plan": r.get("plan_path") or os.path.join(out, "screen_plan.xlsx"),
                    "out": out}
        t["paths"] = paths

        def open_path(k):
            p = paths().get(k)
            if not p or not os.path.exists(p):
                return
            try:
                if os.name == "nt":
                    os.startfile(p)
                else:
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", p])
            except OSError as e:
                show(f"Could not open {p}: {e}")

        def start():
            if state["busy"]:
                return
            folder = var.get().strip().strip('"')
            state["busy"] = True
            t.update(result=None, folder=os.path.abspath(folder) if folder else "")
            refresh_found()
            set_buttons()
            txt.config(state="normal")
            txt.delete("1.0", "end")
            txt.config(state="disabled")

            def work():
                r = None
                try:
                    r = run(folder, lambda s: q.put(("log", s)), mode=mode)
                except BaseException as e:      # run() does not raise; this is the last line of defence
                    q.put(("log", f"STOPPED: {e}"))
                q.put(("done", (mode, r)))
            threading.Thread(target=work, daemon=True).start()
        bar = tk.Frame(frame)
        bar.pack(fill="x", padx=8, pady=8)
        t["build"] = tk.Button(bar, text=build_text, width=24, command=start)
        t["build"].pack(side="left")
        for i, (k, text) in enumerate(opens):
            t["open"][k] = tk.Button(bar, text=text, command=lambda k=k: open_path(k))
            t["open"][k].pack(side="left", padx=(12 if i == 0 else 6, 0))
        entry.bind("<Return>", lambda e: start())
        t.update(var=var, found=found, refresh_found=refresh_found)
        return t

    def poll():
        try:
            while True:
                kind, val = q.get_nowait()
                if kind == "log":
                    show(val)
                else:
                    state["busy"] = False
                    tabs[val[0]]["result"] = val[1]
                    set_buttons()
        except queue.Empty:
            pass
        root.after(60, poll)

    a = make_tab("new", "New Project", "Project folder (L5X, IO list, C&E, P&ID):", "Build Workbook",
                 [("workbook", "Open Workbook"), ("plan", "Open Screen Plan"), ("out", "Open Output Folder")])
    b = make_tab("upgrade", "Upgrade / Mod",
                 "Project folder (gateway backup .gwbk, and the new L5X, IO list, C&E, P&ID as available):",
                 "Build Upgrade Workbook", [("workbook", "Open Upgrade Workbook"), ("out", "Open Output Folder")])
    set_buttons()
    poll()
    ui = {"tabs": nb, "log": txt, "state": state,
          "folder": a["var"], "found": a["found"], "build": a["build"], "open_workbook": a["open"]["workbook"],
          "open_plan": a["open"]["plan"], "open_output": a["open"]["out"], "refresh_found": a["refresh_found"],
          "up_folder": b["var"], "up_found": b["found"], "up_build": b["build"],
          "up_open_workbook": b["open"]["workbook"], "up_open_output": b["open"]["out"]}
    return root, ui


def gui():
    root, _ = make_window()
    root.mainloop()
    return 0


def main(argv):
    if "--version" in argv:
        say_console(f"{APP} {VERSION}")
        return 0
    if "--help" in argv or "-h" in argv:
        say_console(__doc__.strip())
        return 0
    args = [a for a in argv if not a.startswith("--")]
    if not args:
        return gui()
    return 0 if run(args[0], use_ocr="--no-ocr" not in argv, mode="upgrade" if "--upgrade" in argv else "new") else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]) or 0)
