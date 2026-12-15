#!/usr/bin/env python3
"""Build the Excel fee-comparison workbook in the Brightday SOA layout.

Usage: python build_workbook.py scenario.json output.xlsx

Sheets:
  * Fee Comparison — Current vs Recommended in the SOA fee-table layout
    (Status / Product / Balance, then Transaction Fees, Ongoing Fees, an
    optional MDA section, a Total, and the ongoing adviser service fee shown
    separately). Line-item dollar cells are editable (yellow); subtotals,
    the Total and every % column are LIVE formulas, so an adviser can change
    a balance or a fee in Excel and the sheet recalculates.
  * Assumptions & Data — per-product data currency (as-at / source / verified),
    the admin rates used, and the standing caveats.

The layout mirrors references/scenario-schema.md and matches the Word document
produced by build_comparison_doc.py.
"""
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
from calc_fees import calc_scenario, load_products, resolve_product, is_accumulation
from soa_layout import build_model
from features_layout import build_features_model

sys.path.insert(0, str(Path(__file__).resolve().parent.parent.parent / "shared"))
from atomic_write import atomic_write_bytes

NAVY = "1F4E79"
LIGHT = "DDEBF7"
YELLOW = "FFF2CC"
GREY = "F2F2F2"
HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
HDR_FILL = PatternFill("solid", fgColor=NAVY)
SECT_FONT = Font(bold=True, color="FFFFFF")
SECT_FILL = PatternFill("solid", fgColor="4472C4")
BOLD = Font(bold=True)
YELLOW_FILL = PatternFill("solid", fgColor=YELLOW)
SUB_FILL = PatternFill("solid", fgColor=GREY)
TOTAL_FILL = PatternFill("solid", fgColor=LIGHT)
MONEY2 = '"$"#,##0.00'
PCT = '0.00%'
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


def build(scenario_path, out_path):
    scenario = json.loads(Path(scenario_path).read_text(encoding="utf-8"))
    result = calc_scenario(scenario)
    model = build_model(result)
    ncol = len(model["columns"])

    wb = Workbook()
    ws = wb.active
    ws.title = "Fee Comparison"

    # column layout: A = label; per scenario column -> $ col and % col
    def dcol(i):
        return 2 + 2 * i

    def pcol(i):
        return 3 + 2 * i

    last_col = pcol(ncol - 1)

    ws["A1"] = f"Fee Comparison — {scenario.get('client', '')}"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("Ongoing fees, one-year basis at the stated balance. Amounts shown $ p.a. and "
                "% p.a. Yellow cells are editable — subtotals, Total and % recalculate.")
    ws["A2"].font = Font(italic=True, size=9)

    def setcell(r, c, value=None, fmt=None, font=None, fill=None, border=True, align=None):
        cell = ws.cell(row=r, column=c, value=value)
        if fmt:
            cell.number_format = fmt
        if font:
            cell.font = font
        if fill:
            cell.fill = fill
        if border:
            cell.border = BORDER
        if align:
            cell.alignment = align
        return cell

    # ---- header block ----
    r = 4
    setcell(r, 1, "Status", font=HDR_FONT, fill=HDR_FILL)
    for i, s in enumerate(model["columns"]):
        setcell(r, dcol(i), s, font=HDR_FONT, fill=HDR_FILL,
                align=Alignment(horizontal="center"))
        setcell(r, pcol(i), "", font=HDR_FONT, fill=HDR_FILL)
    r += 1
    setcell(r, 1, "Product", font=BOLD, fill=SUB_FILL)
    for i, p in enumerate(model["sub"]):
        setcell(r, dcol(i), p, font=BOLD, fill=SUB_FILL,
                align=Alignment(horizontal="center", wrap_text=True))
        setcell(r, pcol(i), "", fill=SUB_FILL)
    r += 1
    setcell(r, 1, "Balance", font=BOLD)
    bal_row = r
    for i, b in enumerate(model["balances"]):
        setcell(r, dcol(i), b[1], fmt=MONEY2, font=BOLD,
                align=Alignment(horizontal="center"))
        setcell(r, pcol(i), "")
    r += 1

    # ---- body: track dollar-cell rows for subtotal/total formulas ----
    txn_line_rows, ongoing_line_rows, mda_line_rows = [], [], []
    sub_rows = {}  # name -> row

    for row in model["rows"]:
        label, k = row["label"], row["kind"]
        if k == "blank":
            r += 1
            continue
        if k == "header":
            setcell(r, 1, label, font=SECT_FONT, fill=SECT_FILL)
            for c in range(2, last_col + 1):
                setcell(r, c, "", font=SECT_FONT, fill=SECT_FILL)
            r += 1
            continue

        setcell(r, 1, label, font=BOLD if k in ("subtotal", "total", "adviser") else None,
                fill=SUB_FILL if k == "subtotal" else (TOTAL_FILL if k == "total" else None))

        for i, cell in enumerate(row["cells"]):
            dl = get_column_letter(dcol(i))
            dcell = ws.cell(row=r, column=dcol(i))
            pcell = ws.cell(row=r, column=pcol(i))
            dcell.border = BORDER
            pcell.border = BORDER
            dcell.number_format = MONEY2
            pcell.number_format = PCT

            # "Service Not Provided" (text) cells
            if cell and cell[0] == "text":
                dcell.value = cell[1]
                dcell.alignment = Alignment(horizontal="center")
                dcell.font = Font(italic=True, color="808080")
                continue

            dollars = cell[1] if cell else 0
            has_pct = bool(cell) and cell[2] is not None

            if k == "subtotal":
                if label.startswith("Subtotal"):  # transaction subtotal
                    src = txn_line_rows
                else:  # ongoing sub-total
                    src = ongoing_line_rows
                dcell.value = "=SUM(" + ",".join(f"{dl}{rr}" for rr in src) + ")"
                dcell.font = BOLD
                dcell.fill = SUB_FILL
                pcell.fill = SUB_FILL
            elif k == "total":
                # SUM ignores "Service Not Provided" text cells in MDA rows
                parts = [f"{dl}{sub_rows['ongoing']}"] + [f"{dl}{rr}" for rr in mda_line_rows]
                dcell.value = "=SUM(" + ",".join(parts) + ")"
                dcell.font = BOLD
                dcell.fill = TOTAL_FILL
                pcell.fill = TOTAL_FILL
            else:  # line / flat / adviser -> editable dollar value
                dcell.value = round(dollars, 2)
                dcell.fill = YELLOW_FILL

            # percentage formula — only where the SOA layout shows a % (skips
            # flat rows, the transaction Subtotal, and "Service Not Provided")
            if has_pct:
                bal_ref = dcol_bal(i, bal_row)
                pcell.value = f"=IF({bal_ref}=0,0,{dl}{r}/{bal_ref})"
                if k in ("subtotal", "total", "adviser"):
                    pcell.font = BOLD

        # record row indices
        if k in ("line", "flat"):
            # classify by which section we're in
            if label in ("Brokerage", "Switch Fees", "Buy/Sell Fees"):
                txn_line_rows.append(r)
            elif label.startswith("MDA"):
                mda_line_rows.append(r)
            elif label in ("Investment Fee", "Sliding Admin Fee", "Admin Fee (Flat)",
                           "Expense Recovery Fee (Floating)", "Cash Management Fee"):
                ongoing_line_rows.append(r)
        elif k == "subtotal":
            sub_rows["ongoing" if "Sub-Total" in label else "txn"] = r
        r += 1

    # widths
    ws.column_dimensions["A"].width = 32
    for i in range(ncol):
        ws.column_dimensions[get_column_letter(dcol(i))].width = 18
        ws.column_dimensions[get_column_letter(pcol(i))].width = 10
    ws.freeze_panes = "B5"

    # ---------- Assumptions & Data ----------
    nt = wb.create_sheet("Assumptions & Data")
    nt["A1"] = "Data currency, assumptions and caveats"
    nt["A1"].font = Font(bold=True, size=12)
    r = 3

    excluded = [ex for col in result["columns"] for ex in col.get("excluded_accounts", [])]
    if excluded:
        cell = nt.cell(row=r, column=1,
            value="EXCLUDED from this fee comparison — not an Accumulation account, so ongoing "
                  "product fees do not apply / cannot be compared on this basis: " +
                  "; ".join(f"{ex['name']} (${ex['balance']:,.0f}, {ex.get('account_type') or 'non-Accumulation'})"
                            if ex.get("balance") else f"{ex['name']} ({ex.get('account_type') or 'non-Accumulation'})"
                            for ex in excluded))
        cell.font = Font(bold=True)
        r += 2

    pr = result.get("partial_rollover")
    if pr:
        fee = pr.get("fee_pa")
        fee_txt = (f", incurring approximately ${fee:,.0f} p.a. in {pr['fund']}'s own fees"
                   if fee is not None else "")
        nt.cell(row=r, column=1,
            value=f"Partial rollover: ${pr['retained']:,.0f} is retained in {pr['fund']} to "
                  f"preserve the existing insurance cover{fee_txt}. That retained balance and its "
                  f"fees are included in the recommended column (the recommended platform holds the "
                  f"remainder). Insurance premiums are additional and shown separately.")
        r += 2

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
            admin = "; ".join(f"{t['rate']*100:.3f}% to ${t['up_to']:,.0f}" if t["up_to"]
                              else f"{t['rate']*100:.3f}% (no ceiling)" for t in p.get("admin_tiers", []))
            nt.cell(row=r, column=1,
                    value=f"{p['name']} — admin {admin or 'n/a'}"
                          f"{'; fixed $%s p.a.' % p['fixed_fee_pa'] if p.get('fixed_fee_pa') else ''}"
                          f". Fees as at {p.get('as_at', 'user-supplied')}; source: {p.get('source', 'user-supplied')}; "
                          f"verified: {v if v else 'NOT VERIFIED — confirm against current PDS'}")
            r += 1
    r += 1
    for note in [
        "Estimates only. Confirm all figures against the current PDS / fee guide before use in a Statement of Advice.",
        "One-year snapshot at the stated balance; fees change as balances change.",
        "Transaction Fees (brokerage, switch, buy/sell) are contingent one-offs — shown for transparency and EXCLUDED from the ongoing Total.",
        "The Total is the ongoing product cost (platform administration + investment + managed account). Adviser service fees are shown separately.",
        "Cost is one factor in a product recommendation. A s947D replacement analysis also requires benefits, features and consequences of switching.",
        "Insurance premiums excluded unless separately supplied.",
    ]:
        nt.cell(row=r, column=1, value="• " + note)
        r += 1
    nt.column_dimensions["A"].width = 120
    for row in nt.iter_rows(min_row=1, max_row=r):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    # ---------- Features & Benefits sheet ----------
    fmodel = build_features_model(scenario)
    if fmodel and fmodel["sections"]:
        fs = wb.create_sheet("Features & Benefits")
        fs["A1"] = f"Features & Benefits — {scenario.get('client', '')}"
        fs["A1"].font = Font(bold=True, size=14)
        fs["A2"] = ("Product features side by side (s947D). Current entries cite the product's PDS; "
                    "\"Not stated\" must be confirmed before relying on it.")
        fs["A2"].font = Font(italic=True, size=9)
        if fmodel.get("flag_message"):
            fs.merge_cells("A3:E3")
            fs["A3"] = fmodel["flag_message"]
            fs["A3"].font = Font(bold=True, size=10, color="C00000")
            fs["A3"].alignment = Alignment(wrap_text=True, vertical="center")
            fs.row_dimensions[3].height = 30
        heads = ["Category", "Feature", fmodel["current_label"], "Source (current)", fmodel["recommended_label"]]
        for i, h in enumerate(heads, 1):
            cell = fs.cell(row=4, column=i, value=h)
            cell.font = HDR_FONT
            cell.fill = HDR_FILL
            cell.border = BORDER
        rr = 5
        for sec in fmodel["sections"]:
            c = fs.cell(row=rr, column=1, value=sec["category"])
            c.font = SECT_FONT
            for col in range(1, 6):
                cell = fs.cell(row=rr, column=col)
                cell.fill = SECT_FILL
                cell.border = BORDER
            rr += 1
            for row in sec["rows"]:
                vals = ["", row["feature"], row["current"], row["current_source"], row["recommended"]]
                for col, v in enumerate(vals, 1):
                    cell = fs.cell(row=rr, column=col, value=v)
                    cell.border = BORDER
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                    if col == 3 and str(row["current"]).startswith("Not stated"):
                        cell.font = Font(italic=True, color="808080")
                    if col == 4:
                        cell.font = Font(italic=True, size=8, color="808080")
                rr += 1
        for i, w in enumerate([20, 40, 26, 26, 30], 1):
            fs.column_dimensions[get_column_letter(i)].width = w
        fs.freeze_panes = "A5"
        fs.cell(row=rr + 1, column=1,
                value=f"Recommended features: {fmodel['dash_source']}"
                      + (f" (as at {fmodel['dash_as_at']})" if fmodel['dash_as_at'] else "")).font = Font(italic=True, size=8)

    import io
    buf = io.BytesIO()
    wb.save(buf)
    atomic_write_bytes(buf.getvalue(), out_path)
    print(f"Saved {out_path}")


def dcol_bal(i, bal_row):
    """Absolute-ish ref to the balance cell for column i (for % formulas)."""
    return f"{get_column_letter(2 + 2 * i)}{bal_row}"


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.stderr.write(
            "Usage: build_workbook.py <scenario.json> <out_path.xlsx>\n"
            "  scenario.json: the scenario file built in Step 3 (see "
            "references/scenario-schema.md)\n"
            "  out_path.xlsx: e.g. \"Fee Comparison - <Client Name>.xlsx\"\n")
        sys.exit(2)
    build(sys.argv[1], sys.argv[2])
