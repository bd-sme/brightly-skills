#!/usr/bin/env python3
"""Build the Word fee-comparison document in the Brightday SOA table layout.

Usage: python build_comparison_doc.py scenario.json output.docx

Produces a standalone .docx whose fee table matches the Current vs Recommended
comparison tables in a Brightday Statement of Advice (Status / Product /
Balance, then Transaction Fees, Ongoing Fees, an optional Managed Account
section, a Total, and the ongoing adviser service fee shown separately). Save
it to the client's Brightly folder alongside the Excel workbook.

Shares the row model with build_workbook.py via soa_layout.build_model, so the
Word and Excel deliverables are identical in structure.
"""
import sys
import json
from pathlib import Path

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

sys.path.insert(0, str(Path(__file__).resolve().parent))
from calc_fees import calc_scenario, load_products, resolve_product, is_accumulation
from soa_layout import build_model, fmt_cell
from features_layout import build_features_model

sys.path.insert(0, str(Path(__file__).resolve().parent.parent.parent / "shared"))
from atomic_write import atomic_write_bytes

NAVY = "1F4E79"
SECTION = "4472C4"
SUBTOTAL = "D9E1F2"
TOTAL = "BDD7EE"
GREY = "F2F2F2"
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY_TXT = RGBColor(0x80, 0x80, 0x80)
WARN_TXT = RGBColor(0xC0, 0x00, 0x00)


def _shade(cell, hex_color):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hex_color)
    cell._tc.get_or_add_tcPr().append(shd)


def _set(cell, text, *, bold=False, color=None, align="left", size=9, italic=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT,
                   "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "right": WD_ALIGN_PARAGRAPH.RIGHT}[align]
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    return cell


def build(scenario_path, out_path):
    scenario = json.loads(Path(scenario_path).read_text(encoding="utf-8"))
    result = calc_scenario(scenario)
    model = build_model(result)
    pct_dp = scenario.get("pct_dp", 2)
    ncol = len(model["columns"])

    doc = Document()
    for section in doc.sections:
        section.left_margin = section.right_margin = Inches(0.7)

    h = doc.add_heading(f"Fee Comparison — {scenario.get('client', '')}", level=1)
    intro = doc.add_paragraph()
    run = intro.add_run(
        "Ongoing fees on a one-year basis at the stated balance, shown in dollars and as "
        "a percentage per annum. Transaction fees are contingent one-offs shown for "
        "transparency and excluded from the ongoing Total; adviser service fees are shown "
        "separately. Estimates only — confirm against the current PDS before use in advice.")
    run.italic = True
    run.font.size = Pt(8.5)

    table = doc.add_table(rows=0, cols=1 + ncol)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    def add_row():
        return table.add_row().cells

    # header: Status
    cells = add_row()
    _set(cells[0], "Status", bold=True, color=WHITE)
    _shade(cells[0], NAVY)
    for i, s in enumerate(model["columns"]):
        _set(cells[1 + i], s, bold=True, color=WHITE, align="center")
        _shade(cells[1 + i], NAVY)
    # Product
    cells = add_row()
    _set(cells[0], "Product", bold=True)
    _shade(cells[0], GREY)
    for i, p in enumerate(model["sub"]):
        _set(cells[1 + i], p, bold=True, align="center")
        _shade(cells[1 + i], GREY)
    # Balance
    cells = add_row()
    _set(cells[0], "Balance", bold=True)
    for i, b in enumerate(model["balances"]):
        _set(cells[1 + i], fmt_cell(b, pct_dp), bold=True, align="center")

    # body rows
    for row in model["rows"]:
        label, k = row["label"], row["kind"]
        if k == "blank":
            cells = add_row()
            for c in cells:
                _set(c, "", size=4)
            continue
        cells = add_row()
        if k == "header":
            merged = cells[0]
            for j in range(1, 1 + ncol):
                merged = merged.merge(cells[j])
            _set(merged, label, bold=True, color=WHITE)
            _shade(merged, SECTION)
            continue

        is_strong = k in ("subtotal", "total", "adviser")
        _set(cells[0], label, bold=is_strong)
        fill = {"subtotal": SUBTOTAL, "total": TOTAL}.get(k)
        if fill:
            _shade(cells[0], fill)
        for i, cell in enumerate(row["cells"]):
            txt = fmt_cell(cell, pct_dp)
            is_np = bool(cell) and cell[0] == "text"
            _set(cells[1 + i], txt, bold=is_strong, align="center",
                 color=GREY_TXT if is_np else None, italic=is_np)
            if fill:
                _shade(cells[1 + i], fill)

    # column widths
    widths = [Inches(2.4)] + [Inches(5.0 / ncol)] * ncol
    for r in table.rows:
        for c, w in zip(r.cells, widths):
            c.width = w

    # caveats
    doc.add_paragraph()
    cav = doc.add_paragraph()
    cav.add_run("Notes and caveats").bold = True

    excluded = [ex for col in result["columns"] for ex in col.get("excluded_accounts", [])]
    if excluded:
        warn = doc.add_paragraph(style="List Bullet")
        wr = warn.add_run(
            "Excluded from this fee comparison — not an Accumulation account, so ongoing product "
            "fees do not apply / cannot be compared on this basis: " +
            "; ".join(f"{ex['name']} (${ex['balance']:,.0f}, {ex.get('account_type') or 'non-Accumulation'})"
                      if ex.get("balance") else f"{ex['name']} ({ex.get('account_type') or 'non-Accumulation'})"
                      for ex in excluded) + ".")
        wr.bold = True
        wr.font.size = Pt(8.5)

    pr = result.get("partial_rollover")
    if pr:
        fee = pr.get("fee_pa")
        fee_txt = (f", incurring approximately ${fee:,.0f} p.a. in {pr['fund']}'s own fees"
                   if fee is not None else "")
        para = doc.add_paragraph(style="List Bullet")
        run = para.add_run(
            f"Partial rollover: ${pr['retained']:,.0f} is retained in {pr['fund']} to preserve "
            f"the existing insurance cover{fee_txt}. That retained balance and its fees are "
            f"included in the recommended column (the recommended platform holds the remainder). "
            f"Insurance premiums are additional and shown separately.")
        run.font.size = Pt(8.5)

    products = load_products()
    seen = set()
    for col in scenario["columns"]:
        for acc in col["accounts"]:
            if not is_accumulation(acc):
                continue
            p = resolve_product(acc, products)
            if p["name"] in seen:
                continue
            seen.add(p["name"])
            v = p.get("verified", False)
            para = doc.add_paragraph(style="List Bullet")
            run = para.add_run(
                f"{p['name']}: fees as at {p.get('as_at', 'user-supplied')}; "
                f"source: {p.get('source', 'user-supplied')}; "
                f"verified: {v if v else 'NOT VERIFIED — confirm against the current PDS'}.")
            run.font.size = Pt(8.5)
    for note in [
        "One-year snapshot at the stated balance; fees change as balances change.",
        "Transaction fees (brokerage, switch, buy/sell) are contingent one-offs — shown for transparency and excluded from the ongoing Total.",
        "The Total is the ongoing product cost (platform administration + investment + managed account). Adviser service fees are shown separately.",
        "Cost is one factor in a product recommendation. A s947D replacement analysis also requires benefits, features and consequences of switching.",
        "Insurance premiums are excluded unless separately supplied.",
    ]:
        para = doc.add_paragraph(style="List Bullet")
        para.add_run(note).font.size = Pt(8.5)

    # ---------- Features & Benefits comparison ----------
    fmodel = build_features_model(scenario)
    if fmodel and fmodel["sections"]:
        doc.add_page_break()
        doc.add_heading("Features & Benefits Comparison", level=1)
        if fmodel.get("flag_message"):
            warn = doc.add_paragraph()
            wr = warn.add_run(fmodel["flag_message"])
            wr.bold = True
            wr.font.size = Pt(9.5)
            wr.font.color.rgb = WARN_TXT
        lead = doc.add_paragraph()
        r = lead.add_run(
            "Product features side by side. Cost is only one factor in a product replacement — "
            "this covers benefits, features and consequences (s947D). Current-product entries are "
            "sourced from that product's PDS/guide (cited); “Not stated” means the point was "
            "not found and must be confirmed before relying on it.")
        r.italic = True
        r.font.size = Pt(8.5)

        ncol = 3
        table = doc.add_table(rows=0, cols=ncol)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"
        hdr = table.add_row().cells
        _set(hdr[0], "Feature", bold=True, color=WHITE)
        _set(hdr[1], fmodel["current_label"], bold=True, color=WHITE, align="center")
        _set(hdr[2], fmodel["recommended_label"], bold=True, color=WHITE, align="center")
        for c in hdr:
            _shade(c, NAVY)
        for sec in fmodel["sections"]:
            cells = table.add_row().cells
            merged = cells[0]
            for j in range(1, ncol):
                merged = merged.merge(cells[j])
            _set(merged, sec["category"], bold=True, color=WHITE)
            _shade(merged, SECTION)
            for row in sec["rows"]:
                cells = table.add_row().cells
                _set(cells[0], row["feature"], size=8.5)
                # current value + citation beneath
                cells[1].text = ""
                p = cells[1].paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                val = p.add_run(row["current"])
                val.font.size = Pt(8.5)
                if row["current"].startswith("Not stated"):
                    val.italic = True
                    val.font.color.rgb = GREY_TXT
                if row["current_source"]:
                    src = cells[1].add_paragraph().add_run(row["current_source"])
                    src.italic = True
                    src.font.size = Pt(7)
                    src.font.color.rgb = GREY_TXT
                _set(cells[2], row["recommended"], align="center", size=8.5)
        widths = [Inches(2.6), Inches(2.4), Inches(2.4)]
        for r_ in table.rows:
            for c_, w in zip(r_.cells, widths):
                c_.width = w
        note = doc.add_paragraph()
        s = note.add_run(
            f"Recommended features: {fmodel['dash_source']}"
            + (f" (as at {fmodel['dash_as_at']})." if fmodel['dash_as_at'] else "."))
        s.italic = True
        s.font.size = Pt(7.5)

    import io
    buf = io.BytesIO()
    doc.save(buf)
    atomic_write_bytes(buf.getvalue(), out_path)
    print(f"Saved {out_path}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.stderr.write(
            "Usage: build_comparison_doc.py <scenario.json> <out_path.docx>\n"
            "  scenario.json: the scenario file built in Step 3 (see "
            "references/scenario-schema.md)\n"
            "  out_path.docx: e.g. \"Fee Comparison - <Client Name>.docx\"\n")
        sys.exit(2)
    build(sys.argv[1], sys.argv[2])
