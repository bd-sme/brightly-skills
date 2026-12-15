#!/usr/bin/env python3
"""
Fee-comparison sequencing for soatool.

Runs the client-fee-comparison skill's calculator BEFORE the SOA is generated so the
SOA can (a) derive `dash_costs_more` for the cost-note conditional and (b) splice the
actual Current-vs-Recommended fee table into the master's {{PlatformProductTable}}
marker — instead of leaving those to a manual pass or the post-generation Step 5.5.

The fee *scenario* (which current products, balances, recommended Pearl model, adviser
fee) is assembled by the fee skill / adviser and passed to soatool as JSON — soatool
CONSUMES the result; it does not re-derive the scenario (product resolution is
judgement-heavy and belongs to the fee skill).

Cross-skill import: the client-fee-comparison scripts sit in a sibling skill directory.
"""
import os, sys, json

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def _qn(t): return f"{{{_W}}}{t}"

def _fee_scripts_dir():
    """Locate client-fee-comparison/scripts relative to this skill (dev + Brightly layouts)."""
    here = os.path.dirname(os.path.abspath(__file__))
    for cand in (
        os.path.join(here, "..", "client-fee-comparison", "scripts"),
        os.path.join(here, "..", "..", "client-fee-comparison", "scripts"),
    ):
        if os.path.isdir(cand):
            return os.path.abspath(cand)
    return None

_loaded = False
def _load():
    global _loaded, calc_fees, soa_layout
    if _loaded:
        return True
    d = _fee_scripts_dir()
    if not d:
        return False
    if d not in sys.path:
        sys.path.insert(0, d)
    import calc_fees as _cf, soa_layout as _sl   # noqa
    calc_fees, soa_layout = _cf, _sl
    _loaded = True
    return True

def evaluate_scenario(scenario):
    """Return {result, dash_costs_more, current_total, recommended_total} or None if the
    fee skill isn't importable. Assumes column 0 = current, last column = recommended."""
    if not _load():
        return None
    result = calc_fees.calc_scenario(scenario)
    cols = result.get("columns", [])
    if len(cols) < 2:
        return None
    cur, rec = cols[0], cols[-1]
    return {
        "result": result,
        "dash_costs_more": rec["ongoing_total_pa"] > cur["ongoing_total_pa"],
        "current_total": cur["ongoing_total_pa"],
        "recommended_total": rec["ongoing_total_pa"],
    }

# ── Word table renderer (mirrors build_comparison_doc's SOA layout, as lxml) ──
from lxml import etree as _ET
_NAVY, _GREY, _SECTION, _SUBTOTAL, _TOTAL, _WHITE = "1D2951","D9D9D9","960145","EFEFEF","D6E0EA","FFFFFF"

def _rpr(bold=False, color="000000", sz=18):
    rPr=_ET.Element(_qn("rPr"))
    if bold: _ET.SubElement(rPr,_qn("b"))
    _ET.SubElement(rPr,_qn("color")).set(_qn("val"),color)
    _ET.SubElement(rPr,_qn("sz")).set(_qn("val"),str(sz))
    f=_ET.SubElement(rPr,_qn("rFonts")); f.set(_qn("ascii"),"Calibri"); f.set(_qn("hAnsi"),"Calibri")
    return rPr

def _cell(text, bold=False, bg=None, fg="000000", span=None, align=None):
    tc=_ET.Element(_qn("tc")); tcPr=_ET.SubElement(tc,_qn("tcPr"))
    # CT_TcPr order: gridSpan MUST precede shd (Word rejects the reverse as corrupt).
    if span:
        _ET.SubElement(tcPr,_qn("gridSpan")).set(_qn("val"),str(span))
    if bg:
        shd=_ET.SubElement(tcPr,_qn("shd")); shd.set(_qn("val"),"clear"); shd.set(_qn("color"),"auto"); shd.set(_qn("fill"),bg)
    p=_ET.SubElement(tc,_qn("p")); pPr=_ET.SubElement(p,_qn("pPr"))
    if align: _ET.SubElement(pPr,_qn("jc")).set(_qn("val"),align)
    r=_ET.SubElement(p,_qn("r")); r.append(_rpr(bold=bold,color=fg))
    t=_ET.SubElement(r,_qn("t")); t.set("{http://www.w3.org/XML/1998/namespace}space","preserve"); t.text=text or ""
    return tc

def build_product_table_elements(result, pct_dp=2):
    if not _load():
        return []
    model = soa_layout.build_model(result)
    fmt = soa_layout.fmt_cell
    ncol = len(model["columns"])
    tbl=_ET.Element(_qn("tbl")); tblPr=_ET.SubElement(tbl,_qn("tblPr"))
    _ET.SubElement(tblPr,_qn("tblW")).set(_qn("w"),"9360"); tblPr[-1].set(_qn("type"),"dxa")
    borders=_ET.SubElement(tblPr,_qn("tblBorders"))
    for s in ("top","left","bottom","right","insideH","insideV"):
        b=_ET.SubElement(borders,_qn(s)); b.set(_qn("val"),"single"); b.set(_qn("sz"),"4"); b.set(_qn("space"),"0"); b.set(_qn("color"),"CCCCCC")
    # tblLayout must follow tblBorders/shd per CT_TblPrBase ordering (Word rejects wrong order).
    _ET.SubElement(tblPr,_qn("tblLayout")).set(_qn("type"),"fixed")
    grid=_ET.SubElement(tbl,_qn("tblGrid"))
    for w in [3360]+[6000//ncol]*ncol:
        _ET.SubElement(grid,_qn("gridCol")).set(_qn("w"),str(w))
    def row(cells):
        tr=_ET.SubElement(tbl,_qn("tr"))
        for c in cells: tr.append(c)
    # Status / Product / Balance
    row([_cell("Status",bold=True,bg=_NAVY,fg=_WHITE)]+[_cell(s,bold=True,bg=_NAVY,fg=_WHITE,align="center") for s in model["columns"]])
    row([_cell("Product",bold=True,bg=_GREY)]+[_cell(p,bold=True,bg=_GREY,align="center") for p in model["sub"]])
    row([_cell("Balance",bold=True)]+[_cell(fmt(b,pct_dp),bold=True,align="center") for b in model["balances"]])
    for r in model["rows"]:
        k=r["kind"]
        if k=="blank":
            row([_cell("")]+[_cell("") for _ in range(ncol)]); continue
        if k=="header":
            tr=_ET.SubElement(tbl,_qn("tr")); tr.append(_cell(r["label"],bold=True,bg=_SECTION,fg=_WHITE,span=1+ncol)); continue
        strong = k in ("subtotal","total","adviser")
        fill = {"subtotal":_SUBTOTAL,"total":_TOTAL}.get(k)
        cells=[_cell(r["label"],bold=strong,bg=fill)]
        for c in r["cells"]:
            cells.append(_cell(fmt(c,pct_dp),bold=strong,bg=fill,align="center"))
        row(cells)
    return [tbl]

def build_platform_fee_table_elements(result):
    """Render the 'Ongoing Fees | Who Receives This | % on Assets | Amount' recipient
    breakdown for the RECOMMENDED column -- EVERY account in it, not just the first.

    Before 2026-09-15 this only ever read cols[-1]["accounts"][0], so a partial
    rollover's retained-fund residual account (kept open to preserve existing
    insurance) was completely invisible here -- its fees didn't appear as a row,
    and weren't in the "Total ongoing fees" figure either, even though the
    separate Product Cost Comparison table (soa_layout.build_model) already
    showed them. This is the client-facing "who is actually getting paid"
    summary, so the omission mattered more than most.

    The first account keeps its established, specific recipient names (DASH
    Super Simplifier / DASH Investment Services / Pearl Investment House) --
    unchanged for the common single-account case. Any additional account (the
    partial-rollover residual) uses ITS OWN product name as the recipient for
    its own platform-level fees, and gets a bold section row naming it so the
    reader can see which fees belong to which fund. Percentages are computed
    against each account's OWN balance, not the combined total.
    """
    cols = result.get("columns", [])
    if len(cols) < 1 or not cols[-1].get("accounts"):
        return []
    accounts = cols[-1]["accounts"]

    groups = []  # [(account_label, [(fee, who, amount, balance), ...]), ...]
    for i, acc in enumerate(accounts):
        bal = acc.get("balance", 0) or 0
        admin = acc.get("administration", {}) or {}
        inv   = acc.get("investment", {}) or {}
        mda   = acc.get("mda", {}) or {}
        adv   = acc.get("adviser", {}) or {}
        if i == 0:
            platform_name, mda_name = "DASH Super Simplifier", "DASH Investment Services"
        else:
            platform_name = mda_name = acc.get("product") or "Retained fund"
        acc_rows = [
            ("Administration Fee",          platform_name,                        admin.get("tiered_admin", 0)),
            ("Fixed Account Fee",           platform_name,                        admin.get("fixed_account_fee", 0)),
            ("Expense Recovery Fee",        platform_name,                        admin.get("expense_recovery", 0)),
            ("MDA Administration Fee",      mda_name,                             mda.get("admin", 0)),
            ("MDA Provider Fee",            mda_name,                             mda.get("provider", 0)),
            ("Managed Account Fee",         "Pearl Investment House",             mda.get("management", 0)),
            ("Indirect Cost Ratio (ICR)",   "The underlying investment managers", inv.get("icr_fee", 0)),
            ("Ongoing Adviser Service Fee", "Brightday Australia (your adviser)", adv.get("ongoing", 0)),
        ]
        acc_rows = [(f, who, amt, bal) for f, who, amt in acc_rows if amt]
        if acc_rows:
            groups.append((acc.get("product") or platform_name, acc_rows))

    if not groups:
        return []
    total = sum(amt for _, acc_rows in groups for _, _, amt, _ in acc_rows)
    total_bal = sum(acc.get("balance", 0) or 0 for acc in accounts)

    tbl = _ET.Element(_qn("tbl")); tblPr = _ET.SubElement(tbl, _qn("tblPr"))
    _ET.SubElement(tblPr, _qn("tblW")).set(_qn("w"), "9360"); tblPr[-1].set(_qn("type"), "dxa")
    borders = _ET.SubElement(tblPr, _qn("tblBorders"))
    for s in ("top","left","bottom","right","insideH","insideV"):
        b = _ET.SubElement(borders, _qn(s)); b.set(_qn("val"),"single"); b.set(_qn("sz"),"4"); b.set(_qn("space"),"0"); b.set(_qn("color"),"CCCCCC")
    # tblLayout must follow tblBorders/shd per CT_TblPrBase ordering (Word rejects wrong order).
    _ET.SubElement(tblPr, _qn("tblLayout")).set(_qn("type"), "fixed")
    grid = _ET.SubElement(tbl, _qn("tblGrid"))
    for w in (3360, 3000, 1500, 1500):
        _ET.SubElement(grid, _qn("gridCol")).set(_qn("w"), str(w))
    def row(cells):
        tr = _ET.SubElement(tbl, _qn("tr"))
        for c in cells: tr.append(c)
    def pct(a, b): return f"{a/b*100:.2f}% p.a." if b else ""
    def money(a): return f"${a:,.2f}"
    row([_cell(h, bold=True, bg=_NAVY, fg=_WHITE, align=("center" if i else "left"))
         for i, h in enumerate(("Ongoing Fees", "Who Receives This", "% on Assets Invested", "Amount payable by you ($)"))])
    multi = len(groups) > 1
    for label, acc_rows in groups:
        if multi:
            row([_cell(label, bold=True, bg=_SECTION, fg=_WHITE, span=4)])
        shade = True
        for f, who, amt, bal in acc_rows:
            bg = "F2F2F2" if shade else "FFFFFF"
            row([_cell(f, bg=bg), _cell(who, bg=bg), _cell(pct(amt, bal), bg=bg, align="center"), _cell(money(amt), bg=bg, align="center")])
            shade = not shade
    row([_cell("Total ongoing fees", bold=True, bg=_SUBTOTAL), _cell("", bg=_SUBTOTAL),
         _cell(pct(total, total_bal), bold=True, bg=_SUBTOTAL, align="center"), _cell(money(total), bold=True, bg=_SUBTOTAL, align="center")])
    return [tbl]

def insert_platform_fee_table(doc, result, marker="{{PlatformFeeTable}}"):
    els = build_platform_fee_table_elements(result)
    if not els:
        return 0
    body = doc.element.body
    markers = [el for el in list(body) if el.tag == _qn("p") and marker in "".join(t.text or "" for t in el.iter(_qn("t")))]
    for el in markers:
        parent = el.getparent(); idx = list(parent).index(el)
        for i, ne in enumerate(els): parent.insert(idx + 1 + i, ne)
        parent.remove(el)
    return len(markers)

def insert_product_table(doc, result, marker="{{PlatformProductTable}}"):
    els = build_product_table_elements(result)
    if not els:
        return 0
    body=doc.element.body
    markers=[el for el in list(body) if el.tag==_qn("p") and marker in "".join(t.text or "" for t in el.iter(_qn("t")))]
    for el in markers:
        parent=el.getparent(); idx=list(parent).index(el)
        for i,ne in enumerate(els): parent.insert(idx+1+i, ne)
        parent.remove(el)
    return len(markers)
