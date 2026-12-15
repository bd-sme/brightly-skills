#!/usr/bin/env python3
"""Morningstar ETF / LIC export as an extra fee source for listed holdings.

Brightday saves the export as `Morningstar <YYYY-MM-DD>.xlsx` in SharePoint
`Admin ( Do Not Touch )/Superfund PDS`, with sheets:
  ETF  — Ticker, Exchange, "Investment Management Fee (%)"
  LIC  — Symbol, Market, "Ongoing Charge (%)" (preferred) / "Investment Management Fee(%)"
  MIS  — same layout as LIC (listed trusts; read too, first entry per code wins)

Same basis as build_morningstar_fees.py: ETFs on management fee, LICs/LITs on ongoing
charge where Morningstar has it. A fee of exactly 0% is treated as missing: no listed
fund is free, and the export shows blanks as 0 for some ETFs (e.g. IXI).

It is licensed Morningstar data: never commit the export or anything built from it.

Lookup of the export: BRIGHTLY_LISTED_EXPORT env var (the file), else the newest
`Morningstar <date>.xlsx` in the Superfund PDS folder (see mstar_location.py).

Usage:
    python listed_export.py show VAS AFI      # what the export says for these codes
"""
import functools
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from mstar_location import find_superfund_pds_folder  # noqa: E402

_FILE = re.compile(r"^Morningstar (\d{4}-\d{2}-\d{2})\.xlsx$", re.I)


def find_listed_export():
    env = os.environ.get("BRIGHTLY_LISTED_EXPORT", "").strip()
    if env:
        p = Path(env).expanduser()
        return p if p.is_file() else None
    folder = find_superfund_pds_folder()
    if not folder:
        return None
    files = sorted((f for f in folder.glob("Morningstar *.xlsx") if _FILE.match(f.name)),
                   key=lambda f: _FILE.match(f.name).group(1))
    return files[-1] if files else None


def _pct(v):
    """Morningstar percent (0.25 = 0.25%) to a decimal; None if blank, unparseable or 0."""
    if v is None:
        return None
    s = str(v).strip().replace("−", "-").rstrip("%")
    if s == "" or s.upper() == "N/A":
        return None
    try:
        x = round(float(s) / 100.0, 6)
    except ValueError:
        return None
    return x if x > 0 else None


def _rows(ws):
    it = ws.iter_rows(values_only=True)
    header = [str(h or "").strip() for h in next(it, [])]
    for r in it:
        yield {h: (r[i] if i < len(r) else None) for i, h in enumerate(header)}


def parse(path):
    """{'as_at', 'source', 'by_code': {TICKER: entry}}."""
    import openpyxl
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # Morningstar exports have no default style
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        m = _FILE.match(Path(path).name)
        as_at = m.group(1) if m else ""
        by_code = {}
        if "ETF" in wb.sheetnames:
            for row in _rows(wb["ETF"]):
                code = str(row.get("Ticker") or "").strip().upper()
                icr = _pct(row.get("Investment Management Fee (%)", row.get("Investment Management Fee(%)")))
                if code and icr is not None:
                    by_code.setdefault(code, {
                        "name": str(row.get("Name") or "").strip(), "type": "etf",
                        "exchange": str(row.get("Exchange") or "").strip(), "icr_pct": icr,
                        "fee_basis": "management fee (Morningstar ETF export)",
                        "category": str(row.get("Morningstar Category") or ""), "as_at": as_at})
        for sheet in ("LIC", "MIS"):
            if sheet not in wb.sheetnames:
                continue
            for row in _rows(wb[sheet]):
                code = str(row.get("Symbol") or "").strip().upper()
                ongoing, mgmt = _pct(row.get("Ongoing Charge (%)")), _pct(row.get("Investment Management Fee(%)"))
                icr, basis = (ongoing, "ongoing charge (Morningstar LIC export)") if ongoing is not None \
                    else (mgmt, "management fee (Morningstar LIC export)")
                if code and icr is not None:
                    by_code.setdefault(code, {
                        "name": str(row.get("Name") or "").strip(), "type": "lic",
                        "exchange": str(row.get("Market") or "").strip(), "icr_pct": icr,
                        "fee_basis": basis, "category": str(row.get("Morningstar Category") or ""),
                        "as_at": as_at})
        return {"as_at": as_at, "source": Path(path).name, "by_code": by_code}
    finally:
        wb.close()


@functools.lru_cache(maxsize=4)
def _load_cached(path_str, mtime):
    return parse(path_str)


def load_listed_export():
    """Parsed newest export, or an empty table when none is reachable."""
    p = find_listed_export()
    if not p:
        return {"as_at": "", "source": None, "by_code": {}}
    return _load_cached(str(p), p.stat().st_mtime)


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "show":
        print(f"ETF/LIC export: {find_listed_export() or 'none found'}")
        table = load_listed_export()["by_code"]
        for code in sys.argv[2:]:
            e = table.get(code.upper())
            print(f"  {code.upper():<6} " + (f"{e['icr_pct'] * 100:.2f}%  {e['name']} ({e['fee_basis']})" if e else "not in export"))
    else:
        print(__doc__)
