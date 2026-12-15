#!/usr/bin/env python3
"""Fill a Prosperum native template for one client.

    python3 newsoatool/prosperum_native/fill.py inputs.json output.docx

inputs.json (see examples/*.json):
  document        roa_no_change | roa_switch | ofa | review_pre | review_post   (templates/<document>.docx)
  AdviserName     "Scott Brouwer" | "David Jennings"  -> ARN, email, sign-off, AR wording from shared/practices.json
  <Code>          any {{Code}} value (strings / numbers); dates as YYYY-MM-DD are written as '01 October 2021'
  switches        {Key: bool} for {"t": "if"/"unless"} blocks (see the document's wording file "switches")
  portfolio       [{"entity", "accounts": [{"name", "holdings": [{"name", "class", "value", "mc_pct"}]}]}]
  allocation      {"profile_name", "profile": {class: %}, "entity_profiles": {...}, "threshold": 10, "reasons": {...}}
  sales/purchases [{"entity", "account", "name", "amount", "class"}]   (roa_switch)
  proposed_portfolio  same shape as portfolio, after the switch (roa_switch)
  ofa             {"anniversary_date": "YYYY-MM-DD", "fees": [...]}     (ofa, review_post)
  tables          {"Name": {"head": [...], "rows": [[...]], "kinds": [...]}} for generic {"t":"slot","name":"T_Name"}

Nothing is worded here: the words are in wording/*.json (Prosperum's 2026 wording with the spec FIXes applied).
Inputs that are missing stay visible as {{Code}} and are listed; inputs that would produce a wrong document
(totals that don't add, a 0% risk profile, purchases not funded) stop with BLOCKED and no file is written.
"""
import json
import os
import re
import sys
from datetime import date

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "..", "shared"))
import calc as C  # noqa: E402
import calc_ofa as O  # noqa: E402
import calc_switch as S  # noqa: E402
import practice as PR  # noqa: E402
from house_font import calibri_file  # noqa: E402

TEMPLATES = os.path.join(HERE, "templates")
CODE = re.compile(r"\{\{(\w+)\}\}")
NAVY, TINT, WHITE = "003366", "E3F1F9", RGBColor(0xFF, 0xFF, 0xFF)
LICENSEE = {"LicenseeName": "Banyan Securities Pty Ltd", "AFSL": "484139"}
# Never in a client document again (each was found in 2026 Prosperum documents; see Prosperum Template Specs)
FORBIDDEN = [(re.compile(r"\[\s*If\b", re.I), "drafting bracket '[If ...]'"), (re.compile(r"\$Err\b"), "XPLAN merge error"),
             (re.compile(r"DO NOT USE", re.I), "internal label '(DO NOT USE)'"), (re.compile(r"recommedning", re.I), "typo"),
             (re.compile(r"better off", re.I), "outcome promise 'better off'"),
             (re.compile(r"\{\{(?:Slot_|DeleteIf|EndDeleteIf)\w*\}\}"), "unprocessed template marker")]


# ---------------------------------------------------------------- practice / adviser
def practice_values(inputs):
    rec = PR.load("prosperum")
    adv_name = inputs.get("AdviserName")
    adv = (rec.get("advisers") or {}).get(adv_name) or {}
    if not adv:
        raise C.Blocked(f"AdviserName must be one of {sorted(rec.get('advisers', {}))}")
    v = dict(LICENSEE)
    v.update({"PracticeName": rec["name"], "PracticeShortName": rec.get("short_name", rec["name"]),
              "PracticeABN": rec.get("abn", ""), "CARNumber": rec.get("car_number", ""), "PracticePhone": rec.get("phone", ""),
              "PracticeAddress": rec.get("address", ""), "PracticePostalAddress": rec.get("postal_address", ""),
              "PracticeWebsite": rec.get("website", ""), "AdviserName": adv_name, "AdviserARN": adv.get("arn", ""),
              "AdviserEmail": adv.get("email", ""), "AdviserTitle": adv.get("title", ""),
              "AdviserSignoff": adv.get("signoff") or adv_name,
              "ARRelationship": adv.get("relationship", "Authorised Representative of")})
    sw = {"AdviserIsDirector": bool(adv.get("director_statement"))}
    v["DirectorStatement"] = adv.get("director_statement", "")
    return v, sw


# ---------------------------------------------------------------- document helpers
def el_text(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def apply_conditionals(doc, switches):
    """{{DeleteIfNot_X}}..{{EndDeleteIfNot_X}} kept only if X; {{DeleteIf_X}}..{{EndDeleteIf_X}} kept only if not X."""
    body = doc.element.body
    drop, stack, unknown = [], [], set()
    for el in list(body):
        txt = el_text(el).strip()
        m = re.fullmatch(r"\{\{(DeleteIfNot|DeleteIf)_(\w+)\}\}", txt)
        e = re.fullmatch(r"\{\{End(?:DeleteIfNot|DeleteIf)_(\w+)\}\}", txt)
        if m:
            key = m.group(2)
            if key not in switches:
                unknown.add(key)
            val = bool(switches.get(key))
            stack.append(val if m.group(1) == "DeleteIf" else not val)
            drop.append(el)
        elif e:
            stack.pop()
            drop.append(el)
        elif any(stack):
            drop.append(el)
    for el in drop:
        body.remove(el)
    return unknown


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), hex_fill)
    tcPr.append(sh)


def add_table_before(doc, anchor, head, rows, kinds, aligns, widths):
    t = doc.add_table(rows=1 + len(rows), cols=len(head))
    t.style = "Table Grid"
    t.autofit = False
    al = {"left": WD_ALIGN_PARAGRAPH.LEFT, "right": WD_ALIGN_PARAGRAPH.RIGHT}
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        r = c.paragraphs[0].add_run(h); r.bold = True; r.font.color.rgb = WHITE
        c.paragraphs[0].alignment = al[aligns[i]]
        shade(c, NAVY)
    for ri, (row, kind) in enumerate(zip(rows, kinds), start=1):
        for ci, val in enumerate(row):
            c = t.rows[ri].cells[ci]
            r = c.paragraphs[0].add_run(str(val))
            r.font.size = Pt(9)
            if kind in ("group1", "group2", "subtotal", "total", "grand"):
                r.bold = True
            if kind == "group3":
                r.italic = True
            c.paragraphs[0].alignment = al[aligns[ci]]
            if kind in ("group1", "total", "grand"):
                shade(c, TINT)
    for row in t.rows:
        for c, w in zip(row.cells, widths):
            c.width = Cm(w)
    anchor._p.addprevious(t._tbl)


def place(doc, slot, parts):
    anchor = next((p for p in doc.paragraphs if p.text.strip() == "{{Slot_%s}}" % slot), None)
    if anchor is None:
        return False
    for part in parts:
        if part[0] == "para":
            _, text, style = part
            p = anchor.insert_paragraph_before(text, style=style or "Normal")
            p.paragraph_format.space_after = Pt(6)
        else:
            _, head, rows, kinds, aligns, widths = part
            add_table_before(doc, anchor, head, rows, kinds, aligns, widths)
            anchor.insert_paragraph_before("")
    anchor._p.getparent().remove(anchor._p)
    return True


def all_paragraphs(doc):
    yield from doc.paragraphs
    for t in doc.tables:
        for c in t._cells:
            yield from c.paragraphs


def fill_codes(doc, values, missing):
    for p in all_paragraphs(doc):
        for run in p.runs:
            if "{{" not in run.text:
                continue
            def sub(m):
                k = m.group(1)
                if k in values and values[k] not in (None, ""):
                    return str(values[k])
                missing.add(k)
                return m.group(0)
            new = CODE.sub(sub, run.text)
            if "\n" in new:                      # multi-line values (address blocks) become line breaks
                lines = new.split("\n")
                run.text = lines[0]
                for ln in lines[1:]:
                    run.add_break(); run.add_text(ln)
            else:
                run.text = new


def as_text(v):
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
        return C.long_date(v)
    return v


# ---------------------------------------------------------------- slots
def compute_slots(inputs, switches, values, missing, alloc_mode="roa"):
    slots = {}
    pf = inputs.get("portfolio")
    if pf:
        slots["PortfolioValuation"], values["PortfolioTotal"] = C.valuation_parts(pf)
        values["PortfolioTotal"] = C.money(values["PortfolioTotal"])
        parts, outside, _ = C.allocation_parts(pf, inputs.get("allocation"), alloc_mode)
        slots["AssetAllocation"] = parts          # an unfilled reason is reported only if this slot is actually used
        switches.setdefault("AllocationVariance", outside)
        slots["ManagementCosts"] = C.management_cost_parts(pf)
        if (inputs.get("allocation") or {}).get("ranges"):
            slots["Benchmark"] = C.benchmark_parts(inputs["allocation"])
        if inputs.get("allocation", {}).get("profile_name"):
            values.setdefault("ProfileName", inputs["allocation"]["profile_name"])
    if "sales" in inputs or "purchases" in inputs:
        if not (pf and inputs.get("proposed_portfolio")):
            raise C.Blocked("an investment switch needs both portfolio (current) and proposed_portfolio")
        sales = [dict(t, name=("Cash applied - " + t["name"]) if t.get("type") == "cash" else t["name"])
                 for t in inputs.get("sales") or []]
        purchases = inputs.get("purchases") or []
        s, p = C.switch_checks(sales, purchases, inputs.get("cash_available", 0))
        cgt = inputs.get("cgt_total")
        if cgt is not None and float(cgt) > s:
            raise C.Blocked(f"capital gain {C.money(cgt)} cannot exceed total sale proceeds {C.money(s)}")
        if cgt is not None:
            values["CgtTotal"] = C.money(cgt)
        slots["Sales"], _ = C.trades_parts(sales, "Sales")
        slots["Purchases"], _ = C.trades_parts(purchases, "Purchases")
        values.update({"SalesTotal": C.money(s), "PurchasesTotal": C.money(p)})
        sw, vals = S.derive(pf, inputs["proposed_portfolio"], inputs.get("allocation"), sales, purchases)
        for k, v in sw.items():
            switches.setdefault(k, v)
        switches.setdefault("CapitalGains", cgt is not None and float(cgt) != 0)
        values.update(vals)
        slots["ProposedPortfolio"], _ = C.valuation_parts(inputs["proposed_portfolio"], " (proposed)")
        slots["ProposedAllocation"], _ = S.proposed_allocation_parts(pf, inputs["proposed_portfolio"], inputs.get("allocation"))
        slots["ProposedManagementCosts"] = C.management_cost_parts(inputs["proposed_portfolio"])
    ofa = inputs.get("ofa")
    if ofa:
        people = ofa.get("signatories") or []
        if not people or len(people) > 2:
            raise C.Blocked("ofa.signatories must list one or two clients (title and full name), client 1 first")
        slots["OfaFees"], total, est = O.fee_parts(ofa["fees"], [p["table_name"] for p in people])
        slots["Signatures"] = O.signature_parts([p["name"] for p in people])
        values.update(O.consent_dates(ofa["anniversary_date"], inputs.get("DocDate") or date.today().isoformat()))
        values["OfaTotal"] = C.money(total)
        if est and not inputs.get("BalanceDate"):
            missing.add("BalanceDate")
        joint = len(people) == 2
        switches.setdefault("Joint", joint)
        values.update({"IorWe": "We" if joint else "I", "MyOrOur": "our" if joint else "my"})
        switches.setdefault("FeeEstimates", est)
    sig = inputs.get("signatories")
    if sig and "Signatures" not in slots:            # any document with a client signature block (ATP, OSA)
        if len(sig) > 2:
            raise C.Blocked("signatories: one or two clients")
        slots["Signatures"] = O.signature_parts(sig)
        switches.setdefault("Joint", len(sig) == 2)
    for name, tb in (inputs.get("tables") or {}).items():
        rows = tb.get("rows") or []
        kinds = tb.get("kinds") or ["row"] * len(rows)
        n = len(tb["head"])
        slots["T_" + name] = ([("para", tb["intro"], None)] if tb.get("intro") else []) + (
            [("table", tb["head"], rows, kinds, tb.get("aligns") or ["left"] * n, tb.get("widths") or [18.0 / n] * n)]
            if rows else [("para", tb.get("empty", "Nil."), None)])
    return slots


def lint(doc):
    text = "\n".join(p.text for p in all_paragraphs(doc))
    problems = [why for rx, why in FORBIDDEN if rx.search(text)]
    if problems:
        raise C.Blocked("document would contain: " + "; ".join(problems))


def bda_covers(name):
    """Brightday Australia comes first (precedence.json): if shared/practices.json registers a Brightday template for
    this document, return the Brightday tool to use instead; None while the document is a genuine gap."""
    prec = json.load(open(os.path.join(HERE, "precedence.json"), encoding="utf-8"))["documents"]
    rule = prec.get(name)
    if rule is None:
        return f"{name!r} is not registered in precedence.json"
    if PR.load("prosperum").get(rule["defer_to_key"]):
        return rule["use_instead"]
    return None


def build(inputs, respect_precedence=True):
    """respect_precedence=False is for tests and wording checks only; the command line always respects it."""
    name = inputs.get("document")
    path = os.path.join(TEMPLATES, f"{name}.docx")
    if not os.path.exists(path):
        raise C.Blocked(f"unknown document {name!r}")
    if respect_precedence:
        instead = bda_covers(name)
        if instead:
            raise C.Blocked(f"Brightday Australia covers this document - use {instead}")
    values, switches = practice_values(inputs)
    wording = json.load(open(os.path.join(HERE, "wording", f"{name}.json"), encoding="utf-8"))
    switches.update(wording.get("switch_defaults") or {})          # safe defaults declared by the wording file
    switches.update({k: bool(v) for k, v in (inputs.get("switches") or {}).items()})
    values.update({k: as_text(v) for k, v in inputs.items() if isinstance(v, (str, int, float)) and not isinstance(v, bool)})
    values.setdefault("DocDate", C.long_date(date.today()))
    missing = set()
    slots = compute_slots(inputs, switches, values, missing, wording.get("allocation_mode", "roa"))  # may set Joint
    switches.setdefault("Joint", bool(inputs.get("Client2FirstName")))
    switches.setdefault("Single", not switches["Joint"])
    doc = Document(path)
    unknown = apply_conditionals(doc, switches)
    if unknown:
        raise C.Blocked("switches not set for this document: " + ", ".join(sorted(unknown)))
    for slot, parts in slots.items():
        place(doc, slot, parts)
    left = [p.text.strip()[7:-2] for p in doc.paragraphs if p.text.strip().startswith("{{Slot_")]
    if left:
        raise C.Blocked("no data for: " + ", ".join(left))
    fill_codes(doc, values, missing)
    lint(doc)
    return doc, sorted(missing)


def main():
    if len(sys.argv) != 3:
        raise SystemExit(__doc__)
    inputs = json.load(open(sys.argv[1], encoding="utf-8"))
    try:
        doc, missing = build(inputs)
    except C.Blocked as e:
        raise SystemExit(f"BLOCKED: {e}")
    doc.save(sys.argv[2])
    calibri_file(sys.argv[2])
    print("saved", sys.argv[2])
    if missing:
        print("NOT FILLED (left as {{Code}} for the adviser):", ", ".join(missing))


if __name__ == "__main__":
    main()
