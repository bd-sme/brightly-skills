#!/usr/bin/env python3
"""
build_tracker.py -- render collected client rows into the Super & Insurance
Client Tracker: a styled HTML table (Excel-exportable) plus a real .xlsx.

Input: a rows JSON produced by the agent after reading each client's documents.
  Either a bare list of row objects, or {"meta": {...}, "rows": [...]}.
  Each row object is keyed by the column "key"s in references/columns.json.
  Any missing / empty / "TBC" value is rendered as a highlighted "TBC" cell.

Usage:
  python build_tracker.py --rows /tmp/rows.json --outdir "<dest>" \
      --schema ../references/columns.json --scope "Whole book" --date 2026-07-29

Outputs (in --outdir):
  Super_Insurance_Tracker_<date>.html   styled, on-screen, with Download buttons
  Super_Insurance_Tracker_<date>.xlsx   grouped-header workbook (openpyxl)
"""
import argparse, datetime, html, json, os, sys

TBC = "TBC"


def load_schema(path):
    return json.load(open(path, encoding="utf-8"))["groups"]


def flat_columns(groups):
    cols = []
    for g in groups:
        for c in g["columns"]:
            cols.append((g["name"], g["color"], c["key"], c["label"]))
    return cols


def cell_value(row, key):
    v = row.get(key, "")
    if v is None:
        v = ""
    v = str(v).strip()
    is_tbc = (v == "" or v.upper() == TBC)
    return (TBC if is_tbc else v), is_tbc


# ---------------------------------------------------------------- HTML --------

def build_html(groups, rows, meta):
    cols = flat_columns(groups)
    scope = meta.get("scope", "")
    date = meta.get("date", "")
    n = len(rows)

    # header rows: group band (colspan) + column labels
    grp_th = []
    for g in groups:
        grp_th.append(
            f'<th class="grp" colspan="{len(g["columns"])}" '
            f'style="background:{g["color"]}">{html.escape(g["name"])}</th>')
    col_th = []
    for _gn, color, _k, label in cols:
        col_th.append(f'<th class="col" style="border-top:3px solid {color}">'
                      f'{html.escape(label)}</th>')

    body = []
    for row in rows:
        tds = []
        for i, (_gn, color, key, _label) in enumerate(cols):
            val, is_tbc = cell_value(row, key)
            cls = "tbc" if is_tbc else ""
            sticky = ' class="name"' if i == 0 else (f' class="{cls}"' if cls else "")
            tds.append(f"<td{sticky}>{html.escape(val)}</td>")
        body.append("<tr>" + "".join(tds) + "</tr>")

    total_cols = len(cols)
    return HTML_TEMPLATE.format(
        date=html.escape(date), scope=html.escape(scope), count=n,
        total_cols=total_cols,
        group_header="".join(grp_th),
        col_header="".join(col_th),
        rows="".join(body),
    )


HTML_TEMPLATE = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Super &amp; Insurance Client Tracker</title>
<style>
  :root {{ --line:#d9dde1; --hd:#1f4e5f; --tbc:#fff3cd; --tbcbd:#e0b400; }}
  * {{ box-sizing:border-box; }}
  body {{ font:13px/1.4 -apple-system,Segoe UI,Roboto,Arial,sans-serif; margin:0;
         color:#1a1a1a; background:#f4f6f8; }}
  header {{ padding:16px 20px; background:#fff; border-bottom:1px solid var(--line); }}
  h1 {{ font-size:18px; margin:0 0 4px; color:var(--hd); }}
  .meta {{ color:#5a6570; font-size:12px; }}
  .toolbar {{ display:flex; gap:8px; align-items:center; flex-wrap:wrap;
             padding:10px 20px; background:#fff; border-bottom:1px solid var(--line);
             position:sticky; top:0; z-index:6; }}
  .toolbar input {{ padding:6px 10px; border:1px solid var(--line); border-radius:6px;
                   font-size:13px; min-width:220px; }}
  button {{ padding:6px 12px; border:1px solid var(--hd); background:var(--hd); color:#fff;
           border-radius:6px; font-size:13px; cursor:pointer; }}
  button.ghost {{ background:#fff; color:var(--hd); }}
  button:hover {{ opacity:.9; }}
  .legend {{ margin-left:auto; font-size:12px; color:#5a6570; }}
  .legend .swatch {{ display:inline-block; width:12px; height:12px; background:var(--tbc);
                    border:1px solid var(--tbcbd); vertical-align:-2px; margin-right:4px; }}
  .wrap {{ overflow:auto; max-height:calc(100vh - 132px); }}
  table {{ border-collapse:separate; border-spacing:0; white-space:nowrap; }}
  th, td {{ border-right:1px solid var(--line); border-bottom:1px solid var(--line);
           padding:6px 9px; text-align:left; vertical-align:top; }}
  thead th {{ position:sticky; z-index:4; color:#fff; }}
  thead tr:nth-child(1) th {{ top:0; }}
  thead tr:nth-child(2) th {{ top:31px; background:#eef1f3; color:#1a1a1a; z-index:3;
                             font-weight:600; white-space:normal; min-width:120px;
                             max-width:200px; }}
  th.grp {{ text-align:center; font-size:12px; letter-spacing:.3px; }}
  td {{ background:#fff; max-width:280px; overflow:hidden; text-overflow:ellipsis; }}
  tbody tr:nth-child(even) td {{ background:#fafbfc; }}
  tbody tr:hover td {{ background:#eaf3f5; }}
  td.name, thead tr:nth-child(2) th:first-child {{ position:sticky; left:0; z-index:2;
      font-weight:600; box-shadow:1px 0 0 var(--line); }}
  td.name {{ background:#fff; }}
  tbody tr:nth-child(even) td.name {{ background:#fafbfc; }}
  td.tbc {{ background:var(--tbc)!important; color:#8a6d00; font-style:italic; }}
  .hidden {{ display:none; }}
</style></head>
<body>
<header>
  <h1>Super &amp; Insurance Client Tracker</h1>
  <div class="meta">Scope: <b>{scope}</b> &middot; {count} client(s) &middot; Generated {date}
   &middot; Brightday Australia. Cells marked <b>TBC</b> were not found in the client
   file &mdash; confirm and complete manually.</div>
</header>
<div class="toolbar">
  <input id="q" type="search" placeholder="Filter clients (name, adviser, fund&hellip;)"
         oninput="filterRows()">
  <button onclick="downloadExcel()">&#11015; Download Excel (.xls)</button>
  <button class="ghost" onclick="downloadCSV()">&#11015; Download CSV</button>
  <button class="ghost" onclick="window.print()">&#128424; Print</button>
  <span class="legend"><span class="swatch"></span>TBC &mdash; needs manual completion</span>
</div>
<div class="wrap">
  <table id="tracker">
    <thead>
      <tr>{group_header}</tr>
      <tr>{col_header}</tr>
    </thead>
    <tbody>{rows}</tbody>
  </table>
</div>
<script>
function filterRows() {{
  var q = document.getElementById('q').value.toLowerCase();
  document.querySelectorAll('#tracker tbody tr').forEach(function(tr) {{
    tr.classList.toggle('hidden', q && tr.innerText.toLowerCase().indexOf(q) === -1);
  }});
}}
function stamp() {{ return 'Super_Insurance_Tracker_{date}'; }}
function downloadExcel() {{
  var tbl = document.getElementById('tracker').outerHTML;
  var head = '<html xmlns:o="urn:schemas-microsoft-com:office:office" ' +
    'xmlns:x="urn:schemas-microsoft-com:office:excel" ' +
    'xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8">' +
    '<style>td,th{{border:.5pt solid #999;padding:3px;mso-number-format:"\\@";}}' +
    'thead th{{background:#1f4e5f;color:#fff;font-weight:bold;}}</style></head><body>';
  var blob = new Blob(['\\ufeff', head + tbl + '</body></html>'],
                      {{type:'application/vnd.ms-excel'}});
  triggerDownload(blob, stamp() + '.xls');
}}
function downloadCSV() {{
  var rows = [];
  document.querySelectorAll('#tracker tr').forEach(function(tr) {{
    if (tr.parentNode.tagName === 'THEAD' && tr ===
        tr.parentNode.firstElementChild) return; // skip group band row
    var cells = [].map.call(tr.children, function(c) {{
      var t = (c.innerText || '').replace(/"/g, '""'); return '"' + t + '"';
    }});
    // expand group-band colspans are skipped; column header + data align
    rows.push(cells.join(','));
  }});
  var blob = new Blob(['\\ufeff' + rows.join('\\n')], {{type:'text/csv;charset=utf-8'}});
  triggerDownload(blob, stamp() + '.csv');
}}
function triggerDownload(blob, name) {{
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
}}
</script>
</body></html>
"""


# --------------------------------------------------------------- XLSX ---------

def build_xlsx(groups, rows, meta, path):
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
    except Exception as e:
        print(f"(skipping xlsx - openpyxl unavailable: {e})")
        return False

    cols = flat_columns(groups)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tracker"
    thin = Side(style="thin", color="D9DDE1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    white_bold = Font(bold=True, color="FFFFFF", size=11)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    col_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    tbc_fill = PatternFill("solid", fgColor="FFF3CD")
    tbc_font = Font(italic=True, color="8A6D00", size=10)

    # Row 1: group bands (merged). Row 2: column labels.
    ci = 1
    for g in groups:
        span = len(g["columns"])
        grp_fill = PatternFill("solid", fgColor=g["color"].lstrip("#"))
        c = ws.cell(row=1, column=ci, value=g["name"])
        c.fill = grp_fill
        c.font = white_bold
        c.alignment = hdr_align
        c.border = border
        if span > 1:
            ws.merge_cells(start_row=1, start_column=ci, end_row=1, end_column=ci + span - 1)
            for k in range(1, span):
                mc = ws.cell(row=1, column=ci + k)
                mc.fill = PatternFill("solid", fgColor=g["color"].lstrip("#"))
                mc.border = border
        ci += span

    for j, (_gn, color, _key, label) in enumerate(cols, 1):
        c = ws.cell(row=2, column=j, value=label)
        c.fill = PatternFill("solid", fgColor="EEF1F3")
        c.font = Font(bold=True, size=10)
        c.alignment = col_align
        c.border = border

    # Data rows
    for r, row in enumerate(rows, 3):
        for j, (_gn, color, key, _label) in enumerate(cols, 1):
            val, is_tbc = cell_value(row, key)
            c = ws.cell(row=r, column=j, value=val)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=(j != 1))
            if j == 1:
                c.font = Font(bold=True)
            if is_tbc:
                c.fill = tbc_fill
                c.font = tbc_font

    # widths
    for j, (_gn, _c, _k, label) in enumerate(cols, 1):
        w = 26 if j == 1 else min(max(12, len(label) * 0.9), 34)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 42
    ws.freeze_panes = "B3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}{len(rows) + 2}"

    # Info sheet
    info = wb.create_sheet("About")
    for i, (k, v) in enumerate([
        ("Report", "Super & Insurance Client Tracker"),
        ("Scope", meta.get("scope", "")),
        ("Clients", str(len(rows))),
        ("Generated", meta.get("date", "")),
        ("Note", "Amber 'TBC' cells were not found in the client file; confirm manually."),
    ], 1):
        info.cell(row=i, column=1, value=k).font = Font(bold=True)
        info.cell(row=i, column=2, value=v)
    info.column_dimensions["A"].width = 14
    info.column_dimensions["B"].width = 70

    wb.save(path)
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rows", required=True, help="JSON: list of row objects or {meta,rows}")
    ap.add_argument("--outdir", required=True)
    here = os.path.dirname(os.path.abspath(__file__))
    ap.add_argument("--schema", default=os.path.join(here, "..", "references", "columns.json"))
    ap.add_argument("--scope", default="")
    ap.add_argument("--date", default=str(datetime.date.today()))
    ap.add_argument("--merge-into", dest="merge_into",
                    help="Prior canonical rows JSON (ledger). New rows overlay it; "
                         "clients not in --rows keep their prior data.")
    ap.add_argument("--ledger",
                    help="Where to write the canonical rows JSON "
                         "(default: <outdir>/Super_Insurance_Tracker_rows.json)")
    args = ap.parse_args()

    groups = load_schema(args.schema)
    data = json.load(open(args.rows, encoding="utf-8"))
    if isinstance(data, dict):
        rows = data.get("rows", [])
        meta = data.get("meta", {})
    else:
        rows, meta = data, {}
    meta.setdefault("scope", args.scope)
    meta.setdefault("date", args.date)

    if not rows:
        sys.exit("no rows to render")

    # Stamp rows that actually carry extracted data as run on this date (marks
    # them "already run" so future runs skip them unless a recheck is asked for).
    # A bare scaffold placeholder (only client_name + notes) is NOT stamped, so
    # it stays on the to-do list.
    for r in rows:
        data_keys = set(r) - {"client_name", "notes", "_run_date"}
        if data_keys:
            r.setdefault("_run_date", meta["date"])

    # Incremental merge: overlay the new rows onto the prior ledger so a batched
    # or partial run accumulates instead of overwriting the book.
    if args.merge_into and os.path.exists(args.merge_into):
        prior = json.load(open(args.merge_into, encoding="utf-8"))
        prior_rows = prior.get("rows", prior) if isinstance(prior, dict) else prior
        by = {r["client_name"]: r for r in prior_rows if r.get("client_name")}
        order = [r["client_name"] for r in prior_rows if r.get("client_name")]
        for r in rows:
            n = r.get("client_name", "").strip()
            if not n:
                continue
            if n not in by:
                order.append(n)
            by[n] = r
        rows = [by[n] for n in order]

    os.makedirs(args.outdir, exist_ok=True)
    stamp = f"Super_Insurance_Tracker_{meta['date']}"
    html_path = os.path.join(args.outdir, stamp + ".html")
    xlsx_path = os.path.join(args.outdir, stamp + ".xlsx")
    ledger_path = args.ledger or os.path.join(args.outdir, "Super_Insurance_Tracker_rows.json")

    open(html_path, "w", encoding="utf-8").write(build_html(groups, rows, meta))
    print(f"wrote {html_path}")
    if build_xlsx(groups, rows, meta, xlsx_path):
        print(f"wrote {xlsx_path}")
    json.dump({"meta": meta, "rows": rows}, open(ledger_path, "w", encoding="utf-8"),
              indent=1, ensure_ascii=False)
    print(f"wrote {ledger_path}  (canonical ledger - pass as --merge-into next run)")
    done = sum(1 for r in rows if r.get("_run_date"))
    print(f"{len(rows)} client(s) in book; {done} have been run; scope: {meta['scope']}")


if __name__ == "__main__":
    main()
