#!/usr/bin/env python3
"""
Phase 2 — generate the {{RiskAllocationTable}} content from the allocation spreadsheet.

Reads 'Asset Allocation Tables Risk Profile vs Recommended.xlsx' for a (platform, model)
pair and returns:
  - header label (from the sheet)
  - rows: list of {asset, target, rec, var, kind} where kind in
    {group, asset, subtotal, total}
  - subtotals: {defensive, growth, alternative} variance figures
  - commentary: model-appropriate prose EXPLAINING the variance (not "within
    expectations"); scaled to the growth intensity of the profile.

Single source of truth: the table and the commentary come from the same sheet in the
same call, so they can never disagree (kills QA defect #1). No hardcoded numbers.
"""
import os
from openpyxl import load_workbook

_DEFAULT_XLSX = os.path.join(os.path.dirname(__file__), "..", "source_data",
                             "Asset Allocation Tables Risk Profile vs Recommended.xlsx")

def _resolve_xlsx(xlsx_path=None):
    """Explicit path > bundled copy next to this module > sandbox default."""
    if xlsx_path and os.path.exists(xlsx_path):
        return xlsx_path
    bundled = os.path.join(os.path.dirname(__file__),
                           "Asset Allocation Tables Risk Profile vs Recommended.xlsx")
    if os.path.exists(bundled):
        return bundled
    return _DEFAULT_XLSX

# platform token -> sheet prefix
def platform_prefix(platform):
    p = (platform or "").strip().lower()
    if "lite" in p or "saa" in p:  return "SAA"
    if "plus" in p:                return "Plus"
    return "DAA"   # Pearl X / DAA / default

# (prefix, model) -> exact sheet name (handles the irregular names)
SHEET_MAP = {
    ("SAA","Balanced"):"SAA Balanced", ("SAA","Growth"):"SAA Growth",
    ("SAA","High Growth"):"SAA High Gr", ("SAA","High Conviction"):"SAA High Conviction",
    ("DAA","Conservative"):"DAA Conservative", ("DAA","Moderate"):"DAA Moderate",
    ("DAA","Balanced"):"DAA Balanced", ("DAA","Growth"):"DAA Growth",
    ("DAA","High Growth"):"DAA High Growth", ("DAA","High Conviction"):"DAA High Conviction",
    ("Plus","Conservative"):"+ Conservative", ("Plus","Moderate"):"+ Moderate",
    ("Plus","Balanced"):"+ Balanced", ("Plus","Growth"):"+ Growth",
    ("Plus","High Growth"):"Pearl + High Growth",
}

def resolve_sheet(platform, model):
    prefix = platform_prefix(platform)
    key = (prefix, (model or "").strip().title().replace("Etf","ETF"))
    if key in SHEET_MAP:
        return SHEET_MAP[key], prefix
    raise KeyError(f"No allocation sheet for platform={platform!r} model={model!r} "
                   f"(resolved prefix={prefix}, key={key}). "
                   f"Note: Pearl Plus has no High Conviction; Pearl Lite/SAA has no "
                   f"Moderate/Conservative.")

def read_allocation(platform, model, xlsx_path=None):
    sheet, prefix = resolve_sheet(platform, model)
    wb = load_workbook(_resolve_xlsx(xlsx_path), read_only=True, data_only=True)
    ws = wb[sheet]
    grid = [list(r) for r in ws.iter_rows(values_only=True)]

    # Find the formatted right-hand block: locate the cell == 'Variance'
    hr = hc = None
    for ri, row in enumerate(grid):
        for ci, val in enumerate(row):
            if isinstance(val, str) and val.strip() == "Variance":
                hr, hc = ri, ci
                break
        if hr is not None:
            break
    if hr is None:
        raise ValueError(f"'Variance' header not found in sheet {sheet!r}")

    label_c, tgt_c, rec_c, var_c = hc-3, hc-2, hc-1, hc
    header_label = str(grid[hr][label_c] or "").strip()

    def num(v):
        return None if v is None or v == "" else float(v)

    rows = []
    subt = {}
    current_group = None
    GROUPS = {"Defensive Assets":"defensive", "Growth Assets":"growth",
              "Alternative Assets":"alternative"}
    for ri in range(hr+1, len(grid)):
        row = grid[ri]
        label = str(row[label_c]).strip() if row[label_c] is not None else ""
        if not label:
            continue
        tgt, rec, var = num(row[tgt_c]), num(row[rec_c]), num(row[var_c])
        if label in GROUPS:
            rows.append({"asset": label, "kind": "group"})
            current_group = GROUPS[label]
        elif label == "Subtotal":
            rows.append({"asset":"Subtotal","target":tgt,"rec":rec,"var":var,"kind":"subtotal"})
            if current_group:
                subt[current_group] = var
        elif label == "Total":
            rows.append({"asset":"Total","target":tgt,"rec":rec,"var":var,"kind":"total"})
        else:
            rows.append({"asset":label,"target":tgt,"rec":rec,"var":var,"kind":"asset"})
    return {"sheet":sheet,"prefix":prefix,"header_label":header_label,
            "rows":rows,"subtotals":subt}

def variance_commentary(model, alloc):
    """Model-appropriate prose explaining the variance — never a blanket
    'within expectations'. Truthful, references the actual figures."""
    g = alloc["subtotals"].get("growth")
    d = alloc["subtotals"].get("defensive")
    if g is None:
        return "Refer to the allocation table above for the recommended versus target split."
    gp, dp = g*100, (d*100 if d is not None else 0.0)
    m = (model or "").strip().lower()
    high_growth = ("high growth" in m) or ("high conviction" in m) or ("growth" == m)
    direction = "below" if g < 0 else "above"
    if high_growth and g <= -0.05:
        return (
            f"The recommended portfolio's growth allocation sits {abs(gp):.1f}% {direction} "
            f"the theoretical target for this risk profile, with a corresponding "
            f"{abs(dp):.1f}% uplift to defensive and diversifying assets. This is deliberate: "
            f"a near fully-growth target carries a high degree of short-term volatility, and "
            f"a larger diversifying position is used to temper that volatility while retaining "
            f"the portfolio's strong long-term growth objective. A larger variance is therefore "
            f"expected and appropriate for a high-growth model of this kind."
        )
    if abs(g) <= 0.05:
        return (
            f"The recommended allocation tracks the target for this risk profile closely "
            f"(growth variance {gp:+.1f}%), reflecting a diversified portfolio built to the "
            f"profile without material tactical deviation."
        )
    return (
        f"The recommended growth allocation is {abs(gp):.1f}% {direction} the profile target "
        f"({gp:+.1f}%), with defensive assets {abs(dp):.1f}% {'higher' if d and d>0 else 'lower'}. "
        f"This reflects the portfolio's diversification across asset classes to balance return "
        f"and volatility for this profile."
    )

# ─────────────────────────────────────────────
# WORD TABLE RENDERER + SPLICE  (mirrors soatool.build_current_super_table_elements)
# ─────────────────────────────────────────────
from lxml import etree as _ET
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NAVY, _LGRAY, _WHITE, _MGRAY = "1D2951", "F2F2F2", "FFFFFF", "D9D9D9"
def _qn(tag): return f"{{{_W}}}{tag}"

def _pct(x):
    if x is None:
        return ""
    s = f"{x*100:.2f}%"
    return "0.00%" if s == "-0.00%" else s

def _rpr(bold=False, color="000000", sz=20):
    rPr = _ET.Element(_qn("rPr"))
    if bold: _ET.SubElement(rPr, _qn("b"))
    _ET.SubElement(rPr, _qn("color")).set(_qn("val"), color)
    _ET.SubElement(rPr, _qn("sz")).set(_qn("val"), str(sz))
    f = _ET.SubElement(rPr, _qn("rFonts")); f.set(_qn("ascii"), "Calibri"); f.set(_qn("hAnsi"), "Calibri")
    return rPr

def _cell(text, bold=False, bg=None, fg="000000", span=None, align=None, indent=False):
    tc = _ET.Element(_qn("tc"))
    tcPr = _ET.SubElement(tc, _qn("tcPr"))
    # CT_TcPr order: gridSpan MUST precede shd (Word rejects the reverse as corrupt).
    if span:
        _ET.SubElement(tcPr, _qn("gridSpan")).set(_qn("val"), str(span))
    if bg:
        shd = _ET.SubElement(tcPr, _qn("shd"))
        shd.set(_qn("val"), "clear"); shd.set(_qn("color"), "auto"); shd.set(_qn("fill"), bg)
    p = _ET.SubElement(tc, _qn("p"))
    pPr = _ET.SubElement(p, _qn("pPr"))
    if indent:
        _ET.SubElement(pPr, _qn("ind")).set(_qn("left"), "180")
    if align:
        _ET.SubElement(pPr, _qn("jc")).set(_qn("val"), align)
    r = _ET.SubElement(p, _qn("r")); r.append(_rpr(bold=bold, color=fg))
    t = _ET.SubElement(r, _qn("t")); t.text = text or ""
    return tc

def build_allocation_elements(alloc):
    """Return [tbl, commentary_paragraph] lxml elements for splicing."""
    tbl = _ET.Element(_qn("tbl"))
    tblPr = _ET.SubElement(tbl, _qn("tblPr"))
    _ET.SubElement(tblPr, _qn("tblW")).set(_qn("w"), "9360"); tblPr[-1].set(_qn("type"), "dxa")
    borders = _ET.SubElement(tblPr, _qn("tblBorders"))
    for side in ("top","left","bottom","right","insideH","insideV"):
        b = _ET.SubElement(borders, _qn(side))
        b.set(_qn("val"), "single"); b.set(_qn("sz"), "4"); b.set(_qn("space"), "0"); b.set(_qn("color"), "CCCCCC")
    # tblLayout must follow tblBorders/shd per CT_TblPrBase ordering (Word rejects wrong order).
    _ET.SubElement(tblPr, _qn("tblLayout")).set(_qn("type"), "fixed")
    grid = _ET.SubElement(tbl, _qn("tblGrid"))
    for w in (3960, 1800, 1800, 1800):
        _ET.SubElement(grid, _qn("gridCol")).set(_qn("w"), str(w))

    # Header row (navy): label + 3 column headers
    hr = _ET.SubElement(tbl, _qn("tr"))
    hr.append(_cell(alloc["header_label"] or "Asset Class", bold=True, bg=_NAVY, fg=_WHITE))
    for h in ("Your Risk Profile", "Recommendation", "Variance"):
        hr.append(_cell(h, bold=True, bg=_NAVY, fg=_WHITE, align="center"))

    shade = _LGRAY
    for row in alloc["rows"]:
        tr = _ET.SubElement(tbl, _qn("tr"))
        if row["kind"] == "group":
            tr.append(_cell(row["asset"], bold=True, bg=_MGRAY, span=4))
        elif row["kind"] in ("subtotal", "total"):
            bg = _MGRAY if row["kind"] == "total" else _LGRAY
            tr.append(_cell(row["asset"], bold=True, bg=bg))
            for k in ("target","rec","var"):
                tr.append(_cell(_pct(row[k]), bold=True, bg=bg, align="center"))
        else:  # asset
            tr.append(_cell(row["asset"], bg=shade, indent=True))
            for k in ("target","rec","var"):
                tr.append(_cell(_pct(row[k]), bg=shade, align="center"))
            shade = _WHITE if shade == _LGRAY else _LGRAY

    # Commentary paragraph (below the table)
    p = _ET.Element(_qn("p"))
    r = _ET.SubElement(p, _qn("r")); r.append(_rpr(sz=20))
    _ET.SubElement(r, _qn("t")).text = alloc["_commentary"]
    return [tbl, p]

_MODEL_OBJECTIVE = {
    "conservative":   "prioritises capital stability and income, accepting lower long-term returns in exchange for reduced volatility",
    "moderate":       "seeks modest capital growth with an emphasis on stability, suited to a shorter horizon or lower tolerance for risk",
    "balanced":       "balances long-term capital growth with income and a meaningful defensive buffer",
    "growth":         "targets long-term capital growth, accepting higher short-term volatility in exchange for stronger expected returns",
    "high growth":    "aims to maximise long-term capital growth, accepting a high degree of short-term volatility over a long investment horizon",
    "high conviction":"aims to maximise long-term capital growth through a more concentrated, high-conviction allocation, accepting a high degree of short-term volatility over a long investment horizon",
}

def _target_split(alloc, field="target"):
    """Return (growth_pct, defensive_pct) from the allocation rows: field="target" is the
    risk-profile standard, field="rec" the recommended portfolio."""
    group = None
    g = d = 0.0
    for r in alloc["rows"]:
        if r["kind"] == "group":
            a = r["asset"].lower()
            group = "defensive" if "defensive" in a else "growth"  # growth + alternatives -> growth
            continue
        if r["kind"] == "asset" and r.get(field) is not None:
            if group == "defensive":
                d += r[field]
            else:
                g += r[field]
    return g * 100, d * 100

def model_strategy_narrative(model, alloc):
    obj = _MODEL_OBJECTIVE.get((model or "").strip().lower(),
                               "is built to align with your assessed risk profile")
    # The sentence describes the recommended portfolio, so it must quote the Recommendation
    # column (e.g. High Conviction 89/11), not the risk-profile standard (98/2).
    g, d = _target_split(alloc, "rec")
    return (f"Your recommended {(model or '').strip()} portfolio {obj}. It targets approximately "
            f"{g:.0f}% growth assets and {d:.0f}% defensive assets, consistent with your assessed "
            f"risk profile. The specific holdings are set out in the portfolio breakdown above.")

def insert_model_strategy_narrative(doc, platform, model, xlsx_path=None,
                                    marker="{{ModelStrategyNarrative}}"):
    try:
        alloc = read_allocation(platform, model, xlsx_path)
    except (KeyError, ValueError, FileNotFoundError):
        return 0
    text = model_strategy_narrative(model, alloc)
    body = doc.element.body
    markers = [el for el in list(body)
               if el.tag == _qn("p") and marker in "".join(t.text or "" for t in el.iter(_qn("t")))]
    for el in markers:
        for rr in el.findall(_qn("r")):   # drop the marker runs
            el.remove(rr)
        r = _ET.SubElement(el, _qn("r")); r.append(_rpr(sz=20))
        _ET.SubElement(r, _qn("t")).text = text
    return len(markers)


def insert_risk_allocation_table(doc, platform, model, xlsx_path=None,
                                 marker="{{RiskAllocationTable}}"):
    """Find marker paragraph(s) and splice the generated allocation table + commentary.
    Returns number of markers replaced; 0 if platform/model unresolvable (marker left)."""
    try:
        alloc = read_allocation(platform, model, xlsx_path)
    except (KeyError, ValueError, FileNotFoundError):
        return 0
    alloc["_commentary"] = variance_commentary(model, alloc)
    body = doc.element.body
    markers = [el for el in list(body)
               if el.tag == _qn("p")
               and marker in "".join(t.text or "" for t in el.iter(_qn("t")))]
    for el in markers:
        parent = el.getparent(); idx = list(parent).index(el)
        for i, new_el in enumerate(build_allocation_elements(alloc)):
            parent.insert(idx + 1 + i, new_el)
        parent.remove(el)
    return len(markers)


if __name__ == "__main__":
    tests = [("Pearl X","Balanced"), ("Pearl X","High Conviction"),
             ("Pearl Lite","High Growth"), ("Pearl Plus","Growth"),
             ("Pearl X","Conservative")]
    for plat, model in tests:
        a = read_allocation(plat, model)
        print(f"\n===== {plat} / {model}  ->  sheet '{a['sheet']}' (label: {a['header_label']}) =====")
        for r in a["rows"]:
            if r["kind"] == "group":
                print(f"  [{r['asset']}]")
            else:
                print(f"    {r['asset']:24} tgt={r['target']*100:6.2f}%  rec={r['rec']*100:6.2f}%  var={r['var']*100:+6.2f}%")
        print("  subtotals(var):", {k: f"{v*100:+.2f}%" for k,v in a["subtotals"].items()})
        print("  COMMENTARY:", variance_commentary(model, a))
