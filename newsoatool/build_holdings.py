#!/usr/bin/env python3
"""
Generate the SOA "portfolio holdings" table — the client's balance split across the
underlying securities of the recommended Pearl model, matching what paraplanners build
by hand from 'Portfolio Holdings.xlsx'.

Rollover-aware (ties balance + rollover together):
  - Full rollover  -> the whole balance is invested; current fund goes to $0.
  - Partial rollover -> a retention (default $10,000, to keep an insurance opt-in alive)
    stays in the current fund; the rest is invested across the model's securities.

Securities and their model weights come from the LIVE Portfolio Holdings workbook in the
Admin templates folder -- the latest dated "Portfolio Holdings <Month> <Year>.xlsx" in
"Templates/SOA Tables (Needs analysis is here)" (e.g. "Portfolio Holdings Sep 2026.xlsx",
2026-10-20) -- falling back to the copy bundled with this skill if that folder can't be
read (the stable Allocation column). Dollar amounts are computed here = invested x weight, so they always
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
_NAVY, _GREY, _LGRAY, _WHITE, _MAGENTA = "1D2951", "D9D9D9", "F2F2F2", "FFFFFF", "960145"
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

def _sheet_candidates(platform, model):
    """Tab names to try, in order. The workbook names the ethical models "Pearl Plus Ethical <profile>", while the
    fact sheets and pearl_returns.json call the same model "<profile> Ethical" (e.g. Pearl Plus Growth Ethical), so
    "Growth Ethical" also tries "Ethical Growth" (2026-12-17)."""
    first = _sheet_name(platform, model)
    out = [first]
    words = (model or "").split()
    if len(words) > 1 and words[-1].lower() == "ethical":
        out.append(_sheet_name(platform, " ".join(["Ethical"] + words[:-1])))
    return out


def read_holdings(platform, model, xlsx_path=None):
    """Return the ordered list of (security_name, weight) for the model, from the full
    sheet's Allocation column. Returns [] if the sheet isn't found."""
    wb = _open(xlsx_path)
    name = next((n for n in _sheet_candidates(platform, model) if n in wb.sheetnames), None)
    if name is None:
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

def _cell(text, bold=False, bg=None, fg="000000", align=None, span=None):
    tc = etree.Element(_q("tc")); tcPr = etree.SubElement(tc, _q("tcPr"))
    # CT_TcPr order: gridSpan MUST precede shd (Word rejects the reverse as corrupt).
    if span:
        etree.SubElement(tcPr, _q("gridSpan")).set(_q("val"), str(span))
    if bg:
        shd = etree.SubElement(tcPr, _q("shd")); shd.set(_q("val"), "clear"); shd.set(_q("color"), "auto"); shd.set(_q("fill"), bg)
    p = etree.SubElement(tc, _q("p")); pPr = etree.SubElement(p, _q("pPr"))
    if align: etree.SubElement(pPr, _q("jc")).set(_q("val"), align)
    r = etree.SubElement(p, _q("r")); r.append(_rpr(bold=bold, color=fg))
    t = etree.SubElement(r, _q("t")); t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); t.text = text or ""
    return tc

def _money(x):
    return f"${x:,.2f}"

def _pct(x, total):
    return f"{(x / total * 100):.2f}%" if total else "0.00%"

# DASH Super Simplifier PDS (1 Oct 2026): "We require you to maintain a minimum Cash Account
# balance of 2% of the total value of your account balance, or $2,000, whichever is the
# greater." The Pearl models hold Platform Cash at 1.6%-4.8%, so a small balance (or the
# 1.6% High Growth / High Conviction weight at any balance) falls below it.
DASH_MIN_CASH = 2000.0
DASH_MIN_CASH_PCT = 0.02


def _is_platform_cash(name):
    n = (name or "").replace("\xa0", " ").strip().lower()
    return n in ("platform cash", "cash.adi") or n.startswith("platform cash")


def allocate(securities, invested, min_cash=DASH_MIN_CASH, min_cash_pct=DASH_MIN_CASH_PCT):
    """Dollar amount per security: invested x model weight, except that Platform Cash is
    lifted to the DASH minimum cash account (greater of `min_cash_pct` of the account or
    `min_cash`) when the model weight falls short, and every other security is rebalanced
    pro rata to its model weight across what's left. Amounts reconcile to `invested` to
    the cent. Returns [(name, amount)]."""
    invested = round(float(invested), 2)
    amounts = [[n, invested * w] for n, w in securities]
    cash_i = next((i for i, (n, _) in enumerate(securities) if _is_platform_cash(n)), None)
    floor = min(invested, max(min_cash, min_cash_pct * invested))
    if cash_i is not None and invested > 0 and amounts[cash_i][1] < floor:
        other_w = sum(w for i, (_, w) in enumerate(securities) if i != cash_i)
        rest = invested - floor
        for i, (n, w) in enumerate(securities):
            amounts[i][1] = floor if i == cash_i else (rest * w / other_w if other_w else 0.0)
    out = [(n, round(a, 2)) for n, a in amounts]
    # Put any rounding residue on the largest non-cash holding so the column sums exactly.
    diff = round(invested - sum(a for _, a in out), 2)
    if diff and out:
        j = max((i for i in range(len(out)) if i != cash_i), key=lambda i: out[i][1], default=0)
        out[j] = (out[j][0], round(out[j][1] + diff, 2))
    return out


def cash_floor_applied(securities, invested, min_cash=DASH_MIN_CASH, min_cash_pct=DASH_MIN_CASH_PCT):
    """The DASH minimum cash amount when allocate() had to lift Platform Cash to it (the
    model's own Platform Cash weight fell short), else None."""
    invested = round(float(invested), 2)
    cash = [w for n, w in securities if _is_platform_cash(n)]
    floor = round(min(invested, max(min_cash, min_cash_pct * invested)), 2)
    if not cash or invested <= 0 or invested * cash[0] >= floor:
        return None
    return floor


def model_display_name(platform, model):
    """'Pearl Lite High Conviction' — the client-facing model name (never SAA/DAA)."""
    p = (platform or "").strip().lower()
    fam = "Pearl Plus" if "plus" in p else ("Pearl Lite" if ("lite" in p or "saa" in p) else "Pearl X")
    return f"{fam} {(model or '').strip()}".strip()


def cash_note_text(invested, floor, model_name):
    """The client-facing note under the holdings table when Platform Cash was lifted to the
    DASH minimum (adviser wording, 2026-11-10)."""
    pct = floor / invested * 100 if invested else 0
    return ("*Note on cash: DASH Super Simplifier requires each account to hold a minimum Cash "
            "Account balance of the higher of $2,000 and 2% of the account balance. For your DASH "
            f"account of {_money(invested)} the minimum is {_money(floor)}, so Platform Cash has been "
            f"set at {_money(floor)} ({pct:.2f}% of your DASH account) and the other holdings have been "
            "reduced proportionally. The Cash Account is used to pay platform fees and your advice "
            "fees, and a cash management fee of up to 1.50% p.a. applies to the Cash Account balance. "
            "As a result, your portfolio holds more cash, and fewer growth assets, than the "
            f"{model_name} model.")


def _note_paragraph(text):
    p = etree.Element(_q("p")); pPr = etree.SubElement(p, _q("pPr"))
    sp = etree.SubElement(pPr, _q("spacing")); sp.set(_q("before"), "120"); sp.set(_q("after"), "120")
    r = etree.SubElement(p, _q("r")); rPr = _rpr(sz=18)
    rPr.insert(0, etree.Element(_q("i")))
    r.append(rPr)
    t = etree.SubElement(r, _q("t")); t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve"); t.text = text
    return p

def build_holdings_elements(securities, balance, rollover_type, fund_label="{{CurrentSuperFunds}}",
                            retention=DEFAULT_RETENTION, model_name=None):
    """Holdings table in the house 'magenta section bar' format: a navy column header, a magenta
    band per fund (current fund, then DASH Super Simplifier), the securities under DASH, a grey
    Subtotal per band, a % (of the recommended portfolio) column, and a Total. New DASH
    securities show Current = $0 (the client does not hold them yet)."""
    balance = float(balance)
    partial = (str(rollover_type).strip().lower() == "partial")
    retained = retention if partial else 0.0
    invested = max(0.0, balance - retained)

    tbl = etree.Element(_q("tbl")); tblPr = etree.SubElement(tbl, _q("tblPr"))
    etree.SubElement(tblPr, _q("tblW")).set(_q("w"), "9360"); tblPr[-1].set(_q("type"), "dxa")
    borders = etree.SubElement(tblPr, _q("tblBorders"))
    for s in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = etree.SubElement(borders, _q(s)); b.set(_q("val"), "single"); b.set(_q("sz"), "4"); b.set(_q("space"), "0"); b.set(_q("color"), "CCCCCC")
    # tblLayout must follow tblBorders/shd per CT_TblPrBase ordering (Word rejects wrong order).
    etree.SubElement(tblPr, _q("tblLayout")).set(_q("type"), "fixed")
    grid = etree.SubElement(tbl, _q("tblGrid"))
    for w in (3860, 1250, 1250, 1650, 1350):   # Description + Current/Change/Recommended/%
        etree.SubElement(grid, _q("gridCol")).set(_q("w"), str(w))

    def row(cells):
        tr = etree.SubElement(tbl, _q("tr"))
        for c in cells: tr.append(c)

    def band(label):   # full-width magenta section bar
        row([_cell(label, bold=True, bg=_MAGENTA, fg=_WHITE, span=5)])

    def data_row(desc, cur, chg, rec, *, bold=False, bg=None, chg_neg=False):
        chg_txt = ("-" + _money(abs(chg))) if chg_neg else _money(chg)
        row([_cell(desc, bold=bold, bg=bg),
             _cell(_money(cur), bold=bold, bg=bg, align="center"),
             _cell(chg_txt,     bold=bold, bg=bg, align="center"),
             _cell(_money(rec), bold=bold, bg=bg, align="center"),
             _cell(_pct(rec, balance), bold=bold, bg=bg, align="center")])

    # navy column header
    row([_cell("Description", bold=True, bg=_NAVY, fg=_WHITE)] +
        [_cell(h, bold=True, bg=_NAVY, fg=_WHITE, align="center") for h in ("Current", "Change", "Recommended", "%")])

    # ── Current fund band ──
    band(fund_label)
    data_row("Current fund investment option", balance, invested, retained, chg_neg=True)
    data_row("Subtotal", balance, invested, retained, bold=True, bg=_GREY, chg_neg=True)

    # ── DASH Super Simplifier band ──
    band("DASH Super Simplifier")
    shade = _LGRAY
    for name, amt in allocate(securities, invested):   # Platform Cash >= DASH minimum cash
        data_row(name, 0.0, amt, amt, bg=shade)   # new holding: Current $0, Change +amt
        shade = _WHITE if shade == _LGRAY else _LGRAY
    data_row("Subtotal", 0.0, invested, invested, bold=True, bg=_GREY)

    # ── Total (reconciles to the client's actual balance) ──
    row([_cell("Total", bold=True, bg=_GREY),
         _cell(_money(balance), bold=True, align="center"),
         _cell(_money(0.0),     bold=True, align="center"),
         _cell(_money(balance), bold=True, align="center"),
         _cell("100.00%",       bold=True, align="center")])
    floor = cash_floor_applied(securities, invested)
    if floor and model_name:
        # Platform Cash was lifted to the DASH minimum: say so under the table.
        return [tbl, _note_paragraph(cash_note_text(invested, floor, model_name))]
    return [tbl]

def insert_holdings_table(doc, platform, model, balance, rollover_type,
                          marker="{{ModelHoldingsTable}}", xlsx_path=None, retention=DEFAULT_RETENTION,
                          fund_label="{{CurrentSuperFunds}}"):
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
        for i, ne in enumerate(build_holdings_elements(secs, balance, rollover_type,
                                                        fund_label=fund_label, retention=retention,
                                                        model_name=model_display_name(platform, model))):
            parent.insert(idx + 1 + i, ne)
        parent.remove(el)
    return len(markers)
