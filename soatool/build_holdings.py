#!/usr/bin/env python3
"""
Generate the SOA "portfolio holdings" table — the client's balance split across the
underlying securities of the recommended Pearl model, matching what paraplanners build
by hand from 'Portfolio Holdings.xlsx'.

Rollover-aware (ties balance + rollover together):
  - Full rollover  -> the whole balance is invested; current fund goes to $0.
  - Partial rollover -> a retention (default $10,000, to keep an insurance opt-in alive)
    stays in the current fund; the rest is invested across the model's securities.

Securities and their model weights come from Portfolio Holdings.xlsx (the stable
Allocation column). Dollar amounts are computed here = invested x weight, so they always
reconcile to the balance regardless of what was last typed into the spreadsheet.
"""
import calendar
import os
import re
import sys
from openpyxl import load_workbook
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def _q(t): return f"{{{W}}}{t}"
_NAVY, _GREY, _LGRAY, _WHITE = "1D2951", "D9D9D9", "F2F2F2", "FFFFFF"
DEFAULT_RETENTION = 10000.0

# Where the team keeps the live workbook (Mac mini / Windows OneDrive sync). BRIGHTDAY_SOA_TABLES
# overrides the folder; BRIGHTDAY_HOLDINGS_XLSX names one exact workbook.
_SOA_TABLES = "SOA Tables (Needs analysis is here)"
_SOA_TABLES_DIRS = [
    os.path.expanduser("~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Admin ( Do Not Touch )/Templates/" + _SOA_TABLES),
    os.path.expanduser("~/brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/Templates/" + _SOA_TABLES),
]
_MONTHS = {m.lower(): i for i, m in enumerate(calendar.month_abbr) if m}
_MONTHS.update({m.lower(): i for i, m in enumerate(calendar.month_name) if m})
_MONTHS["sept"] = 9
# "Portfolio Holdings.xlsx" or "Portfolio Holdings Sep 2026.xlsx" -- never "Brightday Melbourne ...",
# "... - Copy", Excel lock files ("~$...") or anything in Archive/ (only the folder itself is listed).
_NAME_RE = re.compile(r"^Portfolio Holdings(?: ([A-Za-z]+) (\d{4}))?\.xlsx$", re.IGNORECASE)
_BUNDLED = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Portfolio Holdings.xlsx")
_resolved = None


def _latest_in(folder):
    """The latest-dated Portfolio Holdings workbook directly in `folder`, or None."""
    try:
        names = os.listdir(folder)
    except OSError:
        return None
    best = None
    for n in names:
        m = _NAME_RE.match(n)
        if not m:
            continue
        month = _MONTHS.get((m.group(1) or "").lower(), 0)
        year = int(m.group(2)) if m.group(2) else 0
        if m.group(1) and not month:
            continue  # "Portfolio Holdings Foo 2026" -- not a dated copy
        path = os.path.join(folder, n)
        try:
            key = (year, month, os.path.getmtime(path))
        except OSError:
            continue
        if best is None or key > best[0]:
            best = (key, path)
    return best[1] if best else None


def _xlsx():
    """Path of the holdings workbook to use (resolved once per run, and printed)."""
    global _resolved
    if _resolved:
        return _resolved
    path = os.environ.get("BRIGHTDAY_HOLDINGS_XLSX")
    if not path:
        dirs = ([os.environ["BRIGHTDAY_SOA_TABLES"]] if os.environ.get("BRIGHTDAY_SOA_TABLES") else []) + _SOA_TABLES_DIRS
        for d in dirs:
            path = _latest_in(d)
            if path:
                break
    if not path or not os.path.isfile(path):
        path = _BUNDLED
    _resolved = path
    print(f"[holdings] using {path}", file=sys.stderr)
    return path


def _open(xlsx_path):
    """Open the workbook; if the live copy can't be read (OneDrive not synced, file locked),
    fall back to the bundled copy rather than dropping the holdings table."""
    global _resolved
    path = xlsx_path or _xlsx()
    try:
        return load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        if xlsx_path or path == _BUNDLED:
            raise
        print(f"[holdings] could not read {path} ({e}); using the bundled copy", file=sys.stderr)
        _resolved = _BUNDLED
        return load_workbook(_BUNDLED, read_only=True, data_only=True)

def _sheet_name(platform, model):
    p = (platform or "").strip().lower()
    fam = "Pearl Plus" if "plus" in p else ("Lite" if ("lite" in p or "saa" in p) else "X")
    return f"{fam} {(model or '').strip()}"

def read_holdings(platform, model, xlsx_path=None):
    """Return the ordered list of (security_name, weight) for the model, from the full
    sheet's Allocation column. Returns [] if the sheet isn't found."""
    wb = _open(xlsx_path)
    name = _sheet_name(platform, model)
    if name not in wb.sheetnames:
        return []
    ws = wb[name]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    secs = []
    in_dash = False
    for r in rows:
        label = (str(r[0]).strip() if r and r[0] is not None else "")
        if not label:
            continue
        if label.startswith("DASH Super Simplif"):
            in_dash = True
            continue
        if label in ("Total", "Subtotal"):
            continue
        if in_dash:
            # weight = last numeric cell on the row (the model Allocation %)
            weight = None
            for v in r[1:]:
                if isinstance(v, (int, float)) and 0 < v <= 1:
                    weight = float(v)
            if weight:
                secs.append((label.strip(), weight))
    return secs

# ── Word table ──
def _rpr(bold=False, color="000000", sz=16):
    rPr = etree.Element(_q("rPr"))
    if bold: etree.SubElement(rPr, _q("b"))
    etree.SubElement(rPr, _q("color")).set(_q("val"), color)
    etree.SubElement(rPr, _q("sz")).set(_q("val"), str(sz))
    f = etree.SubElement(rPr, _q("rFonts")); f.set(_q("ascii"), "Calibri"); f.set(_q("hAnsi"), "Calibri")
    return rPr

def _cell(text, bold=False, bg=None, fg="000000", align=None):
    tc = etree.Element(_q("tc")); tcPr = etree.SubElement(tc, _q("tcPr"))
    if bg:
        shd = etree.SubElement(tcPr, _q("shd")); shd.set(_q("val"), "clear"); shd.set(_q("color"), "auto"); shd.set(_q("fill"), bg)
    p = etree.SubElement(tc, _q("p")); pPr = etree.SubElement(p, _q("pPr"))
    if align: etree.SubElement(pPr, _q("jc")).set(_q("val"), align)
    r = etree.SubElement(p, _q("r")); r.append(_rpr(bold=bold, color=fg))
    t = etree.SubElement(r, _q("t")); t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); t.text = text or ""
    return tc

def _money(x):
    return f"${x:,.0f}" if x else "$0"

def build_holdings_elements(securities, balance, rollover_type, fund_label="{{CurrentSuperFunds}}",
                            retention=DEFAULT_RETENTION):
    partial = (str(rollover_type).strip().lower() == "partial")
    retained = retention if partial else 0.0
    invested = max(0.0, float(balance) - retained)

    tbl = etree.Element(_q("tbl")); tblPr = etree.SubElement(tbl, _q("tblPr"))
    etree.SubElement(tblPr, _q("tblW")).set(_q("w"), "9360"); tblPr[-1].set(_q("type"), "dxa")
    borders = etree.SubElement(tblPr, _q("tblBorders"))
    for s in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = etree.SubElement(borders, _q(s)); b.set(_q("val"), "single"); b.set(_q("sz"), "4"); b.set(_q("space"), "0"); b.set(_q("color"), "CCCCCC")
    # tblLayout must follow tblBorders/shd per CT_TblPrBase ordering (Word rejects wrong order).
    etree.SubElement(tblPr, _q("tblLayout")).set(_q("type"), "fixed")
    grid = etree.SubElement(tbl, _q("tblGrid"))
    for w in (5160, 1400, 1400, 1400):
        etree.SubElement(grid, _q("gridCol")).set(_q("w"), str(w))

    def row(cells):
        tr = etree.SubElement(tbl, _q("tr"))
        for c in cells: tr.append(c)

    row([_cell("Description", bold=True, bg=_NAVY, fg=_WHITE)] +
        [_cell(h, bold=True, bg=_NAVY, fg=_WHITE, align="center") for h in ("Current", "Change", "Recommended")])
    # current fund rolled out
    row([_cell(fund_label, bold=True, bg=_GREY),
         _cell(_money(balance), align="center"),
         _cell("-" + _money(invested), align="center"),
         _cell(_money(retained), align="center")])
    # DASH securities
    row([_cell("DASH Super Simplifier", bold=True, bg=_GREY), _cell(""), _cell(""), _cell("")])
    shade = _LGRAY
    total_inv = 0.0
    for name, wt in securities:
        amt = round(invested * wt, 0)
        total_inv += amt
        row([_cell(name, bg=shade),
             _cell(_money(amt), align="center"),
             _cell(_money(amt), align="center"),
             _cell(_money(amt), align="center")])
        shade = _WHITE if shade == _LGRAY else _LGRAY
    # total — reconciles to the client's actual balance (per-security amounts are rounded
    # to whole dollars, so their sum can differ by a few dollars; the total shows the true balance)
    row([_cell("Total", bold=True, bg=_GREY),
         _cell(_money(balance), bold=True, align="center"),
         _cell("$0", bold=True, align="center"),
         _cell(_money(balance), bold=True, align="center")])
    return [tbl]

def insert_holdings_table(doc, platform, model, balance, rollover_type,
                          marker="{{ModelHoldingsTable}}", xlsx_path=None, retention=DEFAULT_RETENTION):
    try:
        secs = read_holdings(platform, model, xlsx_path)
    except Exception:
        secs = []
    if not secs or not balance:
        return 0
    body = doc.element.body
    markers = [el for el in list(body)
               if el.tag == _q("p") and marker in "".join(t.text or "" for t in el.iter(_q("t")))]
    for el in markers:
        parent = el.getparent(); idx = list(parent).index(el)
        for i, ne in enumerate(build_holdings_elements(secs, balance, rollover_type, retention=retention)):
            parent.insert(idx + 1 + i, ne)
        parent.remove(el)
    return len(markers)
