#!/usr/bin/env python3
"""
Rebuild data/morningstar_fees.json from three Morningstar bulk-export CSVs:
  1. Managed funds (keyed by APIR Code) — prefers TCR (P) over Investment Management Fee(%)
  2. ETFs (keyed by Ticker + Exchange) — Investment Management Fee(%) only
  3. LICs/LITs (keyed by ASX Symbol) — prefers Ongoing Charge (%) over Investment Management Fee(%)

Per SKILL.md: "Refresh by re-exporting from Morningstar and rebuilding this file." This is a
full rebuild (not an incremental merge) — the new export supersedes the old one.

Usage:
  python3 build_morningstar_fees.py <managed_funds.csv> <etfs.csv> <lics.csv> <out.json>
"""
import csv
import json
import re
import sys
from pathlib import Path


def _pct(s):
    """Parse a Morningstar percent string ('0.55', '', None, '−1.2') to a decimal fraction."""
    if s is None:
        return None
    s = str(s).strip().replace("−", "-")
    if s == "" or s.upper() == "N/A":
        return None
    try:
        return round(float(s) / 100.0, 6)
    except ValueError:
        return None


def build_managed_funds(path):
    out = {}
    skipped_no_apir = 0
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            apir = (row.get("APIR Code") or "").strip()
            if not apir:
                skipped_no_apir += 1
                continue
            tcr = _pct(row.get("TCR (P)"))
            mgmt = _pct(row.get("Investment Management Fee(%)"))
            icr, basis = (tcr, "TCR prospective (Morningstar)") if tcr is not None else (mgmt, "management fee (Morningstar)")
            if icr is None:
                continue
            out[apir] = {
                "name": (row.get("Name") or "").strip(),
                "type": "managed_fund",
                "icr_pct": icr,
                "fee_basis": basis,
                "category": (row.get("Morningstar Category") or "").strip(),
            }
    print(f"  managed funds: {len(out)} entries, {skipped_no_apir} rows skipped (no APIR code)")
    return out


def build_etfs(path):
    out = {}
    skipped_no_ticker = 0
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            ticker = (row.get("Ticker") or "").strip()
            if not ticker:
                skipped_no_ticker += 1
                continue
            icr = _pct(row.get("Investment Management Fee (%)"))
            if icr is None:
                continue
            out[ticker] = {
                "name": (row.get("Name") or "").strip(),
                "type": "etf",
                "exchange": (row.get("Exchange") or "").strip(),
                "icr_pct": icr,
                "fee_basis": "management fee (Morningstar)",
                "category": (row.get("Morningstar Category") or "").strip(),
            }
    print(f"  ETFs: {len(out)} entries, {skipped_no_ticker} rows skipped (no ticker)")
    return out


def build_lics(path):
    out = {}
    skipped_no_symbol = 0
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            symbol = (row.get("Symbol") or "").strip()
            if not symbol:
                skipped_no_symbol += 1
                continue
            ongoing = _pct(row.get("Ongoing Charge (%)"))
            mgmt = _pct(row.get("Investment Management Fee(%)"))
            icr, basis = (ongoing, "ongoing charge (Morningstar)") if ongoing is not None else (mgmt, "management fee (Morningstar)")
            if icr is None:
                continue
            out[symbol] = {
                "name": (row.get("Name") or "").strip(),
                "type": "lic",
                "exchange": (row.get("Market") or "").strip(),
                "icr_pct": icr,
                "fee_basis": basis,
                "category": (row.get("Morningstar Category") or "").strip(),
            }
    print(f"  LICs/LITs: {len(out)} entries, {skipped_no_symbol} rows skipped (no symbol)")
    return out


def main():
    if len(sys.argv) != 5:
        print(__doc__)
        sys.exit(1)
    managed_path, etf_path, lic_path, out_path = sys.argv[1:5]

    print("Managed funds:")
    managed = build_managed_funds(managed_path)
    print("ETFs:")
    etfs = build_etfs(etf_path)
    print("LICs/LITs:")
    lics = build_lics(lic_path)

    holdings = {}
    collisions = []
    for src in (managed, etfs, lics):
        for k, v in src.items():
            if k in holdings and holdings[k] != v:
                collisions.append(k)
            holdings[k] = v

    if collisions:
        print(f"WARNING: {len(collisions)} key collisions across the three exports (last write wins): {collisions[:20]}")

    from datetime import date
    out = {
        "_source": "Morningstar exports supplied by user, " + date.today().isoformat(),
        "_disclaimer": ("Fee basis per entry: TCR (prospective total cost) where available (managed funds), "
                         "Ongoing Charge where available (LICs/LITs), else investment management fee — the "
                         "latter may understate full RG 97 'investment fees and costs'. Transaction costs not "
                         "included; supply txn_pct from the PDS where material."),
        "_as_at": date.today().isoformat(),
        "holdings": holdings,
    }

    Path(out_path).write_text(json.dumps(out, indent=None, separators=(",", ":"), ensure_ascii=False), encoding="utf-8")
    print(f"\nWrote {len(holdings)} total holdings to {out_path}")


if __name__ == "__main__":
    main()
