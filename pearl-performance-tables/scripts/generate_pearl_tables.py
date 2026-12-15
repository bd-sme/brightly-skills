#!/usr/bin/env python3
"""
Generate the monthly Pearl "Models" and "Instrument Groups" performance tables
from a monthly "Model and Instrument Group and Instrument Data" workbook.

USAGE
-----
    python3 generate_pearl_tables.py "SOURCE.xlsx" [--month "August 2026"]
                                      [--outdir DIR] [--benchmarks CSV]

Reads the SOURCE workbook's "Perf Summary" sheet (the only sheet needed),
filters the Model and Instrument-Group rows, relabels them to the client-facing
names, groups them, inserts benchmark rows, and writes:

    Pearl_Performance_Tables_<MONTH>.xlsx   (two styled tables)
    Pearl_Performance_Tables_<MONTH>.html   (styled preview / screenshot source)

Model benchmark rows (the S&P Blended Equity & Bond indices) ARE in the source
workbook as the XJOEB*.INDX instruments, so those are pulled automatically.

Instrument-Group benchmark rows (BBSW, S&P/ASX 200, Solactive, etc.) are NOT in
the source workbook, so they are read from an editable benchmark CSV
(default: ../references/ig_benchmarks.csv). Update that file each month.

See ../references/mappings.md for the naming, grouping and benchmark mappings.
"""

import argparse
import csv
import os
import re
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# Configuration: naming, grouping and benchmark mapping
# (Documented in references/mappings.md — edit there and here together.)
# ----------------------------------------------------------------------------

PERF_COLS = ["1 Mth", "3 Mths", "1 Yr", "2 Yrs", "3 Yrs", "4 Yrs", "5 Yrs"]

RISK_ORDER = ["Conservative", "Moderate", "Balanced", "Growth", "High Growth"]
VARIANT_ORDER = ["Pearl Lite", "Pearl ESG", "Pearl X", "Pearl Plus"]

# Which S&P Blended index (by INDX code) benchmarks each risk profile.
# There is no dedicated Moderate index, so Moderate is benchmarked to Balanced.
RISK_TO_INDX = {
    "Conservative": "XJOEBC.INDX",
    "Moderate":     "XJOEBB.INDX",
    "Balanced":     "XJOEBB.INDX",
    "Growth":       "XJOEBG.INDX",
    "High Growth":  "XJOEBHG.INDX",
}

ASSETCLASS_ORDER = ["Cash", "Fixed Income", "Real Assets",
                    "Alternatives", "Australian Shares", "International Shares"]

# Asset class per Instrument-Group code (stable across months for the Pearl range).
IG_ASSETCLASS = {
    "IG0016": "Cash",
    "IG0013": "Fixed Income", "IG0014": "Fixed Income", "IG0015": "Fixed Income",
    "IG0011": "Real Assets",
    "IG0012": "Alternatives",
    "IG0001": "Australian Shares", "IG0002": "Australian Shares",
    "IG0003": "Australian Shares", "IG0004": "Australian Shares",
    "IG0005": "Australian Shares",
    "IG0006": "International Shares", "IG0007": "International Shares",
    "IG0008": "International Shares", "IG0009": "International Shares",
    "IG0010": "International Shares", "IG0017": "International Shares",
}

# Instrument-Group codes that need a bespoke display name (override rule-based cleanup).
IG_NAME_OVERRIDE = {
    "IG0017": "Pearl Global Leaders",
}


def clean_name(name):
    """Apply the SAA/DAA/ESG/Focussed relabelling rules used in the client tables."""
    n = name.strip()
    n = n.replace("(SAA)", "Lite")     # Pearl (SAA) X -> Pearl Lite X
    n = n.replace("(DAA)", "")          # Pearl (DAA) X -> Pearl X   (marker dropped)
    n = n.replace("Focussed", "Focused")
    n = re.sub(r"\s+", " ", n).strip()  # collapse doubled spaces
    return n


def model_display_and_risk(source_name):
    """Return (display_name, risk_profile, variant) for a Model source name."""
    n = source_name.strip()
    is_esg = "ESG" in n
    if "(SAA)" in n and is_esg:
        variant = "Pearl ESG"
    elif "(SAA)" in n:
        variant = "Pearl Lite"
    elif "(DAA)" in n:
        variant = "Pearl X"
    elif "Plus" in n:
        variant = "Pearl Plus"
    else:
        variant = "Pearl"

    suffix = n
    for token in ["Pearl X (SAA) ESG", "Pearl X (SAA)", "Pearl X (DAA)", "Pearl Plus"]:
        if suffix.startswith(token):
            suffix = suffix[len(token):]
            break
    suffix = suffix.replace("ESG", "").strip()
    suffix = re.sub(r"\s+", " ", suffix)

    if "High Conviction" in suffix or "High Growth" in suffix:
        risk = "High Growth"
    else:
        risk = suffix

    display = f"{variant} {suffix}".strip()
    return display, risk, variant


def pct(v):
    """Format a decimal fraction (0.0098) as a percent string ('0.98%'). '-' for missing."""
    if v is None or v == "-" or (isinstance(v, str) and not v.strip()):
        return "-"
    try:
        return f"{float(v) * 100:.2f}%"
    except (TypeError, ValueError):
        return "-"


def pct_from_percent(v):
    """Format a value already in percent units (from the benchmark CSV)."""
    if v is None or v == "" or (isinstance(v, str) and not v.strip()):
        return ""
    try:
        return f"{float(v):.2f}%"
    except (TypeError, ValueError):
        return ""


# ----------------------------------------------------------------------------
# Readers
# ----------------------------------------------------------------------------

def read_perf_summary(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if "Perf Summary" not in wb.sheetnames:
        sys.exit(f"ERROR: '{path}' has no 'Perf Summary' sheet. Sheets: {wb.sheetnames}")
    ws = wb["Perf Summary"]
    records = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r or r[1] is None:
            continue
        records.append({
            "type": str(r[1]).strip(),
            "code": str(r[2]).strip() if r[2] is not None else "",
            "name": str(r[3]).strip() if r[3] is not None else "",
            "perf": list(r[4:11]),
        })
    wb.close()
    return records


def load_ig_benchmarks(csv_path):
    """Return (benchmarks_by_asset_class, periods_seen_set)."""
    bench = {}
    periods = set()
    if not os.path.exists(csv_path):
        return bench, periods
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            ac = (row.get("asset_class") or "").strip()
            if not ac:
                continue
            periods.add((row.get("period") or "").strip())
            bench[ac] = {
                "label": (row.get("label") or "").strip(),
                "perf": [(row.get(c) or "").strip()
                         for c in ["1M", "3M", "1Y", "2Y", "3Y", "4Y", "5Y"]],
            }
    return bench, periods


# ----------------------------------------------------------------------------
# Table builders
# ----------------------------------------------------------------------------

def build_models_table(records):
    models = [r for r in records if r["type"] == "Model"]
    indx = {r["code"]: r for r in records if r["code"].endswith(".INDX")}

    enriched = []
    for m in models:
        display, risk, variant = model_display_and_risk(m["name"])
        enriched.append({**m, "display": display, "risk": risk, "variant": variant})

    def sort_key(m):
        rr = RISK_ORDER.index(m["risk"]) if m["risk"] in RISK_ORDER else 99
        vr = VARIANT_ORDER.index(m["variant"]) if m["variant"] in VARIANT_ORDER else 99
        return (rr, vr, m["code"])
    enriched.sort(key=sort_key)

    out = []
    for risk in RISK_ORDER:
        group = [m for m in enriched if m["risk"] == risk]
        if not group:
            continue
        for m in group:
            out.append({"kind": "data", "code": m["code"], "name": m["display"],
                        "class": m["risk"], "perf": [pct(v) for v in m["perf"]]})
        b = indx.get(RISK_TO_INDX.get(risk))
        if b:
            mm = re.match(r".*-\s*(.+)$", b["name"])
            profile = mm.group(1).strip() if mm else risk
            label = f"S&P/ASX Blended Equity & Bond - {profile} Index"
            out.append({"kind": "bench", "code": "", "name": label,
                        "class": "", "perf": [pct(v) for v in b["perf"]]})
        out.append({"kind": "spacer"})
    if out and out[-1]["kind"] == "spacer":
        out.pop()
    return out


# "Cash + 3%" is, by definition, the 30 Day BBSW return plus 3% p.a., pro-rated
# per period. So it is derived from the Cash/BBSW row rather than sourced.
CASH_PLUS_MARGIN = [0.25, 0.75, 3.0, 3.0, 3.0, 3.0, 3.0]   # 1M,3M,1Y,2Y,3Y,4Y,5Y


def derive_cash_plus3(cash_perf):
    """Cash/BBSW perf (percent-unit strings) -> 'Cash + 3%' perf (formatted)."""
    out = []
    for v, m in zip(cash_perf, CASH_PLUS_MARGIN):
        s = str(v).strip()
        if not s:
            out.append("")
            continue
        try:
            out.append(f"{float(s) + m:.2f}%")
        except ValueError:
            out.append("")
    return out


def build_ig_table(records, ig_bench, bench_stale=False):
    igs = [r for r in records if r["type"] == "Instrument Group"]
    enriched = []
    for g in igs:
        ac = IG_ASSETCLASS.get(g["code"], "Other")
        name = IG_NAME_OVERRIDE.get(g["code"], clean_name(g["name"]))
        enriched.append({**g, "ac": ac, "display": name})

    def sort_key(g):
        ar = ASSETCLASS_ORDER.index(g["ac"]) if g["ac"] in ASSETCLASS_ORDER else 99
        return (ar, g["code"])
    enriched.sort(key=sort_key)

    out = []
    for ac in ASSETCLASS_ORDER:
        group = [g for g in enriched if g["ac"] == ac]
        if not group:
            continue
        for g in group:
            out.append({"kind": "data", "code": g["code"], "name": g["display"],
                        "class": ac, "perf": [pct(v) for v in g["perf"]]})
        b = ig_bench.get(ac)
        if b:
            if bench_stale:
                # Do NOT carry a previous month's figures — blank the cells and flag.
                out.append({"kind": "bench", "code": "", "name": b["label"],
                            "class": "", "perf": [""] * 7, "needs_data": True})
            else:
                cash = ig_bench.get("Cash")
                is_cash_plus3 = b["label"].replace(" ", "").lower().startswith("cash+3")
                if (is_cash_plus3 and cash
                        and any(str(x).strip() for x in cash["perf"])):
                    perf_out = derive_cash_plus3(cash["perf"])   # definitional
                else:
                    perf_out = [pct_from_percent(v) for v in b["perf"]]
                out.append({"kind": "bench", "code": "", "name": b["label"],
                            "class": "", "perf": perf_out})
        out.append({"kind": "spacer"})
    if out and out[-1]["kind"] == "spacer":
        out.pop()
    return out


# ----------------------------------------------------------------------------
# Writers
# ----------------------------------------------------------------------------

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(bold=True, color="FFFFFF")
BENCH_FONT = Font(bold=True)
BENCH_FILL = PatternFill("solid", fgColor="D9E1F2")
NEED_FILL = PatternFill("solid", fgColor="FFF2CC")   # amber = data required
NEED_FONT = Font(bold=True, color="9C5700")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def write_xlsx(path, month, models_rows, ig_rows):
    wb = openpyxl.Workbook()
    _write_sheet(wb.active, "Models", month, "Models", "Risk Profile", models_rows)
    _write_sheet(wb.create_sheet("Instrument Groups"), "Instrument Groups",
                 month, "Instrument Groups", "Asset Class", ig_rows)
    wb.save(path)


def _write_sheet(ws, sheet_title, month, title, third_col, rows):
    ws.title = sheet_title
    headers = ["Code", "TypeName", third_col] + PERF_COLS
    ws.cell(row=1, column=1, value=f"{title} — {month}").font = Font(bold=True, size=14)
    hdr_row = 3
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=hdr_row, column=c, value=h)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center" if c > 3 else "left")
        cell.border = BORDER
    r = hdr_row + 1
    for row in rows:
        if row["kind"] == "spacer":
            r += 1
            continue
        needs = row.get("needs_data")
        name = row["name"]
        if needs:
            name = f"{name}  ⚠ {month} index data required"
        vals = [row["code"], name, row["class"]] + row["perf"]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.border = BORDER
            if c > 3:
                cell.alignment = Alignment(horizontal="right")
            if needs:
                cell.font = NEED_FONT
                cell.fill = NEED_FILL
            elif row["kind"] == "bench":
                cell.font = BENCH_FONT
                cell.fill = BENCH_FILL
        r += 1
    for c, w in enumerate([12, 46, 22] + [9] * 7, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=1)


def write_html(path, month, models_rows, ig_rows):
    def table_html(title, third_col, rows):
        head = "".join(f"<th>{h}</th>" for h in ["Code", "TypeName", third_col] + PERF_COLS)
        body = []
        for row in rows:
            if row["kind"] == "spacer":
                body.append('<tr class="spacer"><td colspan="10">&nbsp;</td></tr>')
                continue
            needs = row.get("needs_data")
            cls = "needs" if needs else ("bench" if row["kind"] == "bench" else "data")
            name = row["name"]
            if needs:
                name = (f'{name} <span class="flag">⚠ {month} index '
                        f'data required</span>')
            cells = [f'<td class="code">{row["code"]}</td>',
                     f'<td class="name">{name}</td>',
                     f'<td class="cls">{row["class"]}</td>']
            cells += [f'<td class="num">{p}</td>' for p in row["perf"]]
            body.append(f'<tr class="{cls}">' + "".join(cells) + "</tr>")
        return (f'<h2>{title}</h2><table><thead><tr>{head}</tr></thead>'
                f'<tbody>{"".join(body)}</tbody></table>')

    html = f"""<!doctype html><html><head><meta charset="utf-8">
<title>Pearl Performance Tables — {month}</title>
<style>
 body{{font-family:Segoe UI,Arial,sans-serif;margin:32px;color:#1a1a1a;}}
 h1{{font-size:26px;margin-bottom:4px;}}
 h2{{font-size:20px;margin:28px 0 8px;}}
 .sub{{color:#666;margin-top:0;}}
 table{{border-collapse:collapse;width:100%;font-size:13px;margin-bottom:24px;}}
 th,td{{border:1px solid #cfcfcf;padding:5px 8px;}}
 thead th{{background:#1F4E78;color:#fff;text-align:center;}}
 thead th:nth-child(-n+3){{text-align:left;}}
 td.num{{text-align:right;font-variant-numeric:tabular-nums;}}
 tr.bench td{{background:#D9E1F2;font-weight:700;}}
 tr.needs td{{background:#FFF2CC;font-weight:700;color:#9C5700;}}
 .flag{{color:#9C5700;font-weight:700;white-space:nowrap;}}
 tr.spacer td{{border:none;height:8px;}}
 td.code{{font-family:Consolas,monospace;}}
</style></head><body>
<h1>Pearl Performance Tables</h1>
<p class="sub">Reporting period: {month}</p>
{table_html("Models", "Risk Profile", models_rows)}
{table_html("Instrument Groups", "Asset Class", ig_rows)}
</body></html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------

def derive_month(path):
    base = os.path.basename(path).upper()
    m = re.search(r"(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\.?\s*(\d{4})", base)
    if m:
        names = {"JAN": "January", "FEB": "February", "MAR": "March", "APR": "April",
                 "MAY": "May", "JUN": "June", "JUL": "July", "AUG": "August",
                 "SEP": "September", "OCT": "October", "NOV": "November", "DEC": "December"}
        return f"{names[m.group(1)]} {m.group(2)}"
    return "Unknown Period"


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    default_bench = os.path.join(here, "..", "references", "ig_benchmarks.csv")

    ap = argparse.ArgumentParser(description="Generate the monthly Pearl performance tables.")
    ap.add_argument("source", help="Path to the monthly source .xlsx")
    ap.add_argument("--month", default=None, help='Reporting period label, e.g. "August 2026"')
    ap.add_argument("--outdir", default=None,
                    help="Output directory (default: same folder as the source file)")
    ap.add_argument("--benchmarks", default=default_bench,
                    help="Path to ig_benchmarks.csv")
    args = ap.parse_args()

    if not os.path.exists(args.source):
        sys.exit(f"ERROR: source file not found: {args.source}")

    month = args.month or derive_month(args.source)
    outdir = args.outdir or os.path.dirname(os.path.abspath(args.source))
    os.makedirs(outdir, exist_ok=True)

    print(f"Reading source: {args.source}")
    records = read_perf_summary(args.source)
    n_models = sum(r["type"] == "Model" for r in records)
    n_igs = sum(r["type"] == "Instrument Group" for r in records)
    print(f"  {len(records)} rows in Perf Summary ({n_models} models, {n_igs} instrument groups)")
    if n_models == 0 or n_igs == 0:
        sys.exit("ERROR: no Model / Instrument Group rows found — is this the right workbook?")

    ig_bench, bench_periods = load_ig_benchmarks(args.benchmarks)
    stale = False
    if ig_bench:
        print(f"  IG benchmarks loaded for: {', '.join(ig_bench)}")
        labelled = {p for p in bench_periods if p}
        if labelled and month not in labelled:
            stale = True
            print("\n  " + "!" * 68)
            print(f"  !! IG BENCHMARKS LOOK STALE: ig_benchmarks.csv is marked "
                  f"'{'/'.join(sorted(labelled))}'")
            print(f"  !! but you are generating '{month}'. The Instrument-Group")
            print(f"  !! benchmark rows (BBSW, S&P/ASX 200, Solactive, ...) are NOT in")
            print(f"  !! the workbook, so they are left BLANK and flagged 'data required'.")
            print(f"  !! Update references/ig_benchmarks.csv (values AND the 'period'")
            print(f"  !! column) with this month's figures, then re-run to fill them in.")
            print("  " + "!" * 68 + "\n")
        elif not labelled:
            print("  NOTE: ig_benchmarks.csv has no 'period' stamp — cannot check "
                  "whether its values are current for this month.")
    else:
        print(f"  WARNING: no IG benchmarks found at {args.benchmarks} "
              f"(Instrument-Group benchmark rows will be omitted).")

    models_rows = build_models_table(records)
    ig_rows = build_ig_table(records, ig_bench, bench_stale=stale)

    tag = re.sub(r"\s+", "_", month)
    xlsx_out = os.path.join(outdir, f"Pearl_Performance_Tables_{tag}.xlsx")
    html_out = os.path.join(outdir, f"Pearl_Performance_Tables_{tag}.html")
    write_xlsx(xlsx_out, month, models_rows, ig_rows)
    write_html(html_out, month, models_rows, ig_rows)
    print(f"\nWrote:\n  {xlsx_out}\n  {html_out}")
    if stale:
        print(f"\n  REMINDER: the Instrument-Group benchmark rows were left BLANK and "
              f"flagged '{month} index data required' (CSV is marked "
              f"'{'/'.join(sorted(p for p in bench_periods if p))}'). Update "
              f"ig_benchmarks.csv for {month} and re-run before publishing.")


if __name__ == "__main__":
    main()
