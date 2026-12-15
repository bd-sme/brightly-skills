#!/usr/bin/env python3
"""Morningstar Super Screener export as an extra fee source for super/pension options.

Brightday saves the export as `Morningstar_Super_Screener_<YYYY-MM-DD>.xlsx` in SharePoint
`Admin ( Do Not Touch )/Superfund PDS`. It lists ~3,500 super, pension and TTR investment
options with Morningstar's prospective Total Cost Ratio (TCR) and management fee. Many
industry/public-sector fund options have no APIR code, so as well as the APIR code each
option is keyed by its exact Morningstar investment name (e.g. "AustralianSuper Balanced Sup").

It is licensed Morningstar data: never commit the export or anything built from it.

Lookup of the export: BRIGHTLY_SUPER_SCREENER env var (the file), else the newest
Morningstar_Super_Screener_*.xlsx in the Superfund PDS folder (see mstar_location.py).

Usage:
    python super_screener.py search "australiansuper balanced"   # find exact option names
"""
import functools
import os
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from mstar_location import find_superfund_pds_folder  # noqa: E402

PATTERN = "Morningstar_Super_Screener_*.xlsx"
_DATE = re.compile(r"(\d{4}-\d{2}-\d{2})")


def norm_name(s):
    """Case- and whitespace-insensitive option name key."""
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def find_super_screener():
    env = os.environ.get("BRIGHTLY_SUPER_SCREENER", "").strip()
    if env:
        p = Path(env).expanduser()
        return p if p.is_file() else None
    folder = find_superfund_pds_folder()
    if not folder:
        return None
    def date_of(p):
        m = _DATE.search(p.name)
        return (m.group(1) if m else "", p.name)
    # newest by the date in the filename; skip Office lock files (~$...)
    files = sorted((f for f in folder.glob(PATTERN) if not f.name.startswith("~$")), key=date_of)
    return files[-1] if files else None


def _pct(v):
    """Morningstar percent (0.67 = 0.67%) to a decimal fraction; None if blank."""
    if v is None:
        return None
    s = str(v).strip().replace("−", "-").rstrip("%")
    if s == "" or s.upper() == "N/A":
        return None
    try:
        return round(float(s) / 100.0, 6)
    except ValueError:
        return None


def parse(path):
    """{'as_at', 'source', 'by_apir': {APIR: entry}, 'by_name': {norm name: entry}}."""
    import openpyxl
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")  # Morningstar exports have no default style
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        rows = wb.worksheets[0].iter_rows(values_only=True)
        header = [str(h or "").strip() for h in next(rows)]
        ix = {h: i for i, h in enumerate(header)}
        need = {"Investment Name", "APIR Code", "TCR (P)"}
        missing = need - set(ix)
        if missing:
            raise ValueError(f"{Path(path).name}: not a Super Screener export (missing {sorted(missing)})")
        mgmt_col = next((c for c in ("Investment Management Fee", "Investment Management Fee(%)",
                                     "Investment Management Fee (%)") if c in ix), None)
        m = _DATE.search(Path(path).name)
        as_at = m.group(1) if m else ""
        by_apir, by_name = {}, {}
        for r in rows:
            def get(col):
                i = ix.get(col)
                return r[i] if i is not None and i < len(r) else None
            name = str(get("Investment Name") or "").strip()
            if not name:
                continue
            tcr, mgmt = _pct(get("TCR (P)")), _pct(get(mgmt_col)) if mgmt_col else None
            icr, basis = (tcr, "TCR prospective (Morningstar Super Screener)") if tcr is not None \
                else (mgmt, "management fee (Morningstar Super Screener)")
            if icr is None:
                continue
            entry = {"name": name, "type": "super_option", "icr_pct": icr, "fee_basis": basis,
                     "legal_type": str(get("Legal Type") or ""), "category": str(get("Morningstar Category") or ""),
                     "as_at": as_at}
            apir = str(get("APIR Code") or "").strip().upper()
            if apir:
                entry["apir"] = apir
                by_apir.setdefault(apir, entry)
            by_name.setdefault(norm_name(name), entry)
        return {"as_at": as_at, "source": Path(path).name, "by_apir": by_apir, "by_name": by_name}
    finally:
        wb.close()


@functools.lru_cache(maxsize=4)
def _load_cached(path_str, mtime):
    return parse(path_str)


def load_super_screener():
    """Parsed newest export, or an empty table when none is reachable."""
    p = find_super_screener()
    if not p:
        return {"as_at": "", "source": None, "by_apir": {}, "by_name": {}}
    return _load_cached(str(p), p.stat().st_mtime)


def search(query, limit=25):
    words = norm_name(query).split()
    table = load_super_screener()
    hits = [e for k, e in table["by_name"].items() if all(w in k for w in words)]
    return sorted(hits, key=lambda e: e["name"])[:limit]


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "search":
        src = find_super_screener()
        print(f"Super Screener: {src or 'none found'}")
        for e in search(" ".join(sys.argv[2:])):
            print(f"  {e['name']:<60} {e['icr_pct'] * 100:.2f}%  {e.get('apir', ''):<10} {e['legal_type']}")
    else:
        print(__doc__)
