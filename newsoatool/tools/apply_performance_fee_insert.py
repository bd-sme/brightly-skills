#!/usr/bin/env python3
"""
Adds the "Pearl Performance Fee" section to newsoatool/Master_SOA_Template.docx, wrapped in
{{DeleteIfNoPearlPerformanceFee}} ... {{EndDeleteIfNoPearlPerformanceFee}} so soatool keeps it for Pearl platforms only.
Since 2026-11-19 (owner decision) it sits at the end of Appendix 2: Background to Strategy Recommendations, starting on
its own page, with a worked $100,000 example table; "Our investment strategy" points to it and the cost comparison note
names Appendix 2. A fresh build first places it after the Pearl fact sheet, then moves it; an existing insert is moved.

Wording: shared/pearl_performance_fee.json (draft pending owner approval). Idempotent: if a Heading 2 with the insert
title is already present nothing is written. Body / heading / marker formatting is cloned from existing paragraphs.

  python newsoatool/tools/apply_performance_fee_insert.py           add the insert and save the template
  python newsoatool/tools/apply_performance_fee_insert.py --check   report present / missing, exit 1 if missing (no writes)
"""
import argparse
import copy
import json
import os
import sys

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm
from docx.table import Table

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "Master_SOA_Template.docx")
WORDING = os.path.join(HERE, "..", "..", "shared", "pearl_performance_fee.json")
FACTSHEET_IMAGE = "image4.png"   # keep in step with model_assets.FACTSHEET_MEDIA


def para_text(p):
    return "".join(t.text or "" for t in p._p.iter(qn("w:t"))).strip()


def find(doc, pred, style=None):
    for p in doc.paragraphs:
        if (style is None or p.style.name == style) and pred(para_text(p)):
            return p
    return None


def factsheet_paragraph(doc):
    rels = {rid: rel.target_ref for rid, rel in doc.part.rels.items() if "image" in rel.reltype}
    for p in doc.paragraphs:
        for blip in p._p.iter(qn("a:blip")):
            if rels.get(blip.get(qn("r:embed")), "").endswith(FACTSHEET_IMAGE):
                return p
    return None


def clone(ref, parts, after=None):
    """A new paragraph with ref's paragraph properties (never its list numbering) and the given runs: [(text, bold)]."""
    el = copy.deepcopy(ref._p)
    for child in list(el):
        if child.tag != qn("w:pPr"):
            el.remove(child)
    ppr = el.find(qn("w:pPr"))
    if ppr is not None:
        for n in ppr.findall(qn("w:numPr")):
            ppr.remove(n)
    para = Paragraph(el, ref._parent)
    ref_run = next((r for r in ref.runs if r.font.size or r.font.name), None)
    for text, bold in parts:
        r = para.add_run(text)
        if bold:
            r.bold = True
        if ref_run is not None:
            r.font.size = ref_run.font.size
            r.font.name = ref_run.font.name
    if after is not None:
        para.paragraph_format.space_after = Pt(after)
    return para


def _el_text(el):
    return "".join(x.text or "" for x in el.iter(qn("w:t"))).strip()


def _is_page_break(el):
    return el.tag == qn("w:p") and not _el_text(el) and any(b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br")))


def has(doc, snippet):
    return any(snippet in para_text(p) for p in doc.paragraphs)


def remove_old_example(doc, ex):
    """Remove a worked example built from earlier wording (page break, "Worked example:" heading, intro, table, notes),
    i.e. everything between the Example paragraph and the closing paragraph of the Example section."""
    first, last = ex["paragraphs"][0], ex["paragraphs"][-1]
    body = doc.element.body
    els = list(body)
    texts = ["".join(x.text or "" for x in e.iter(qn("w:t"))).strip() for e in els]
    try:
        a = texts.index(first)
        b = texts.index(last, a + 1)
    except ValueError:
        return False
    if not any(t.startswith("Worked example:") for t in texts[a + 1:b]):
        return False
    for e in els[a + 1:b]:
        body.remove(e)
    return True


def highlight_example_rows(tbl, tb):
    """Shade and bold the rows named in tb["highlight_rows"] (the portfolio value before and after the fee) so the eye
    goes to them. Returns True if anything changed; running it again changes nothing."""
    from docx.oxml import OxmlElement
    fill = tb.get("highlight_fill", "DCE3EF")
    want = set(tb.get("highlight_rows", []))
    changed = False
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if not tcs or "".join(x.text or "" for x in tcs[0].iter(qn("w:t"))).strip() not in want:
            continue
        for tc in tcs:
            tcpr = tc.find(qn("w:tcPr"))
            if tcpr is None:
                tcpr = OxmlElement("w:tcPr")
                tc.insert(0, tcpr)
            shd = tcpr.find(qn("w:shd"))
            if shd is None or shd.get(qn("w:fill")) != fill:
                if shd is None:
                    shd = OxmlElement("w:shd")
                    tcpr.append(shd)
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:color"), "auto")
                shd.set(qn("w:fill"), fill)
                changed = True
            for r in tc.iter(qn("w:r")):
                rpr = r.find(qn("w:rPr"))
                if rpr is None:
                    rpr = OxmlElement("w:rPr")
                    r.insert(0, rpr)
                if rpr.find(qn("w:b")) is None:
                    rpr.insert(0, OxmlElement("w:b"))
                    changed = True
    return changed


def example_table(doc, tb):
    """The worked-example table already in the template (found by its first row label), or None."""
    first = tb["rows"][0][0]
    for tbl in doc.element.body.iter(qn("w:tbl")):
        cells = [("".join(x.text or "" for x in tc.iter(qn("w:t")))).strip() for tc in tbl.iter(qn("w:tc"))]
        if first in cells and tb["head"][1] in cells:
            return tbl
    return None


def pf_example_block(doc, tb, body_ref):
    """The worked example: page break, subheading, intro, the table, then one paragraph per year (elements in order)."""
    head = tb["head"]
    table = doc.add_table(rows=1 + len(tb["rows"]), cols=len(head))
    try:
        table.style = "Table Grid"
    except Exception:
        pass
    table.autofit = False
    for i, h in enumerate(head):
        table.rows[0].cells[i].paragraphs[0].add_run(h).bold = True
    for r, row in enumerate(tb["rows"], start=1):
        for i, text in enumerate(row):
            table.rows[r].cells[i].paragraphs[0].add_run(text)
    tbl = table._tbl
    tbl.getparent().remove(tbl)
    table = Table(tbl, body_ref._parent)
    ref_run = next((r for r in body_ref.runs if r.font.size or r.font.name), None)
    for row in table.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))      # a row never splits across pages
        for i, (c, w) in enumerate(zip(row.cells, [Cm(6.0)] + [Cm(10.0 / (len(row.cells) - 1))] * (len(row.cells) - 1))):
            c.width = w
            for cp in c.paragraphs:
                cp.paragraph_format.space_after = Pt(0)
                cp.paragraph_format.keep_with_next = True                     # keep the table on one page
                cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT if i else WD_ALIGN_PARAGRAPH.LEFT
                for r in cp.runs:
                    if ref_run is not None:
                        r.font.size = ref_run.font.size
                        r.font.name = ref_run.font.name
    page_break = clone(body_ref, [])                                          # the worked example starts its own page
    page_break.add_run().add_break(WD_BREAK.PAGE)
    sub = clone(body_ref, [(tb["heading"], True)], after=3)
    sub.paragraph_format.keep_with_next = True
    intro = clone(body_ref, [(tb["intro"], False)], after=6)
    intro.paragraph_format.keep_with_next = True
    highlight_example_rows(tbl, tb)
    out = [page_break, sub, intro, tbl, clone(body_ref, [])]
    out += [clone(body_ref, [(x, False)], after=6) for x in tb.get("after", [])]
    return out


def add_worked_example(doc, pf, dry):
    ex = next((x for x in pf["sections"] if x.get("table")), None)
    if ex is None:
        return []
    if has(doc, ex["table"]["intro"]):
        tbl = example_table(doc, ex["table"])
        if tbl is None:
            raise SystemExit("performance fee worked example table not found")
        hl = highlight_example_rows(copy.deepcopy(tbl) if dry else tbl, ex["table"])
        return ["performance fee worked example present",
                "performance fee value rows highlight added" if hl else "performance fee value rows highlighted"]
    anchor = find(doc, lambda x: x == ex["paragraphs"][0])
    if anchor is None:
        raise SystemExit("performance fee Example paragraph not found in the template")
    if not dry:
        remove_old_example(doc, ex)
        cur = anchor._p
        for el in pf_example_block(doc, ex["table"], anchor):
            el = el._p if hasattr(el, "_p") else el
            cur.addnext(el)
            cur = el
    return ["performance fee worked example added"]


def place_performance_fee(doc, pf, dry):
    """Keep the block at the end of Appendix 2 on its own page; point to it from "Our investment strategy" and the cost note."""
    log = []
    els = list(doc.element.body)
    texts = [_el_text(e) for e in els]
    title = next(i for i, e in enumerate(els) if texts[i] == pf["title"] and e.tag == qn("w:p"))
    start = max(i for i in range(title) if texts[i] == "{{DeleteIfNoPearlPerformanceFee}}")
    end = next(i for i in range(title, len(els)) if texts[i] == "{{EndDeleteIfNoPearlPerformanceFee}}")
    heads = [i for i, e in enumerate(els) if e.tag == qn("w:p") and Paragraph(e, doc._body).style.name == "Heading 1"]
    a2 = next((i for i in heads if texts[i].startswith("Appendix 2:")), None)    # the headings, not the contents page
    a3 = next((i for i in heads if texts[i].startswith("Appendix 3:")), None)
    if a2 is None or a3 is None:
        raise SystemExit("Appendix 2 / Appendix 3 headings not found")
    close = max(i for i in range(a2, a3) if _is_page_break(els[i]))           # the page break that ends Appendix 2
    if a2 < start and end < close:
        log.append("performance fee in Appendix 2")
    else:
        if not dry:
            block = els[start:end + 1]
            if len(block) > 2 and _is_page_break(block[-2]):                  # the old one-page insert closed with a break
                old = block.pop(-2)
                old.getparent().remove(old)
            if not _is_page_break(block[1]):                                  # start the section on its own page
                pb = clone(Paragraph(els[title + 1], doc._body), [])
                pb.add_run().add_break(WD_BREAK.PAGE)
                block.insert(1, pb._p)
            for el in block:
                els[close].addprevious(el)
        log.append("performance fee moved to Appendix 2")
    if has(doc, pf["strategy_reference"]):
        log.append("investment strategy reference present")
    else:
        fs = factsheet_paragraph(doc)
        prev = fs._p.getprevious() if fs is not None else None
        if prev is None or not _is_page_break(prev):
            raise SystemExit("Investment strategy anchor not found: expected a page break before the Pearl fact sheet")
        src = prev.getprevious()
        while src is not None and not (src.tag == qn("w:p") and _el_text(src) and not _el_text(src).startswith("{{")):
            src = src.getprevious()

        def same_as(text):                                                     # src's paragraph AND run formatting (theme fonts)
            el = copy.deepcopy(src)
            runs = el.findall(qn("w:r"))
            for child in list(el):
                if child.tag != qn("w:pPr") and child is not runs[0]:
                    el.remove(child)
            for child in list(runs[0]):
                if child.tag != qn("w:rPr"):
                    runs[0].remove(child)
            t = copy.deepcopy(src.find(".//" + qn("w:t")))
            t.text = text
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            runs[0].append(t)
            return el
        if not dry:
            for el in (same_as("{{DeleteIfNoPearlPerformanceFee}}"), same_as(pf["strategy_reference"]),
                       same_as("{{EndDeleteIfNoPearlPerformanceFee}}")):
                prev.addprevious(el)
        log.append("investment strategy reference added")
    cr = pf.get("cost_reference")
    if cr:
        old = next((p for p in doc.paragraphs if cr["old"] in para_text(p)), None)
        if old is None:
            log.append("cost note reference ok")
        else:
            if not dry:
                full = "".join(r.text for r in old.runs).replace(cr["old"], cr["new"])
                old.runs[0].text = full
                for r in old.runs[1:]:
                    r.text = ""
            log.append("cost note reference fixed")
    return log


def apply(doc, dry=False):
    log = [insert_block(doc, dry)]
    with open(WORDING, encoding="utf-8") as f:
        pf = json.load(f)
    if dry and log[0].endswith("added"):
        return "; ".join(log)
    log += add_worked_example(doc, pf, dry)
    log += place_performance_fee(doc, pf, dry)
    return "; ".join(log)


def insert_block(doc, dry=False):
    with open(WORDING, encoding="utf-8") as f:
        pf = json.load(f)
    if find(doc, lambda x: x == pf["title"], "Heading 2"):
        return "performance fee insert present"
    body_ref = find(doc, lambda t: t.startswith("Links to the investment documents"), "Normal")
    marker_ref = find(doc, lambda t: t == "{{DeleteIfNoDebts}}")
    h2_ref = find(doc, lambda t: t.startswith("Product Disclosure Statements and Target Market Determinations"), "Heading 2")
    if body_ref is None or marker_ref is None or h2_ref is None:
        raise SystemExit("Template anchors not found (plain body paragraph / DeleteIf marker / Heading 2). Has the template been restructured?")
    fs_para = factsheet_paragraph(doc)
    brk = fs_para._p.getnext() if fs_para is not None else None
    if brk is None or not any(b.get(qn("w:type")) == "page" for b in brk.iter(qn("w:br"))):
        raise SystemExit("Fact sheet anchor not found: expected the Pearl fact sheet image followed by a page-break paragraph")
    paras = [clone(marker_ref, [("{{DeleteIfNoPearlPerformanceFee}}", False)]), clone(h2_ref, [(pf["title"], False)]),
             clone(body_ref, [(pf["intro"], False)], after=6)]
    for s in pf["sections"]:
        sub = clone(body_ref, [(s["heading"], True)], after=3)
        sub.paragraph_format.keep_with_next = True
        paras.append(sub)
        paras += [clone(body_ref, [(x, False)], after=6) for x in s["paragraphs"]]
        for n, item in enumerate(s.get("list", []), start=1):
            li = clone(body_ref, [(f"{n}.  {item}", False)], after=3)
            li.paragraph_format.left_indent = Pt(18)
            paras.append(li)
        paras += [clone(body_ref, [(x, False)], after=6) for x in s.get("after", [])]
    page_break = clone(body_ref, [])
    page_break.add_run().add_break(WD_BREAK.PAGE)
    paras += [page_break, clone(marker_ref, [("{{EndDeleteIfNoPearlPerformanceFee}}", False)])]
    if not dry:
        cur = brk
        for p in paras:
            cur.addnext(p._p)
            cur = p._p
    return "performance fee insert added"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--template", default=TEMPLATE)
    a = ap.parse_args()
    doc = Document(a.template)
    msg = apply(doc, dry=a.check)
    print(msg)
    changed = any(m.endswith(("added", "fixed", "moved to Appendix 2")) for m in msg.split("; "))
    if a.check:
        sys.exit(1 if changed else 0)
    if changed:
        doc.save(a.template)


if __name__ == "__main__":
    main()
