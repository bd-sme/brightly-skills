#!/usr/bin/env python3
"""
Regression test (2026-11-09): fee calculations must use the LATEST PDS.

The DASH Super Simplifier fees were still from the 18 Dec 2024 PDS after the 1 Oct 2026
PDS landed (expense recovery 0.03% -> 0.05%; excess administration expenses 0.026% ->
0.088%, previously not modelled). Superseded PDSs should be archived, but if not, the
most recent version must be found first.

Checks:
  - build_pds_index picks the newest date-prefixed PDS, ignores Archive/, lists a
    not-yet-archived old PDS after the new one, and flags undated files;
  - calc_fees warns when a product's `as_at` is older than the latest PDS;
  - the DASH entry matches the 1 Oct 2026 PDS (0.49% admin fees and costs on $50k).

Run: python3 -m pytest tests/test_latest_pds_for_fees.py
"""
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "client-fee-comparison" / "scripts"))
import build_pds_index as bpi  # noqa: E402
import calc_fees as cf  # noqa: E402


def test_pds_date_from_filename():
    assert bpi.pds_date("20261001-Super Simplifier Product Disclosure Statement (PDS).pdf") == "2026-10-01"
    assert bpi.pds_date("2026-10-01 Super Simplifier PDS.pdf") == "2026-10-01"
    assert bpi.pds_date("Super Simplifier PDS 1 October 2026.pdf") == "2026-10-01"
    assert bpi.pds_date("Super Simplifier Product Disclosure Statement (PDS) (1).pdf") is None


def test_index_picks_latest_and_ignores_archive(tmp_path):
    dash = tmp_path / "Retail Funds" / "Dash"
    (dash / "Archive").mkdir(parents=True)
    (dash / "Archive" / "20230701-Super Simplifier PDS.pdf").write_bytes(b"%PDF")
    (dash / "20241218-Super Simplifier PDS.pdf").write_bytes(b"%PDF")     # not archived yet
    (dash / "20261001-Super Simplifier PDS.pdf").write_bytes(b"%PDF")
    (dash / "Fee guide.pdf").write_bytes(b"%PDF")                          # undated
    out = tmp_path / "index.json"
    bpi.build(tmp_path, out)
    e = json.loads(out.read_text(encoding="utf-8"))["funds"]["Dash"]
    assert e["latest_pds"] == "Retail Funds/Dash/20261001-Super Simplifier PDS.pdf"
    assert e["latest_pds_date"] == "2026-10-01"
    assert e["pds_files"][:2] == ["Retail Funds/Dash/20261001-Super Simplifier PDS.pdf",
                                  "Retail Funds/Dash/20241218-Super Simplifier PDS.pdf"]
    assert not any("Archive" in f for f in e["pds_files"])
    assert e["undated_pds"] is True


def test_warns_when_fees_older_than_latest_pds():
    idx = {"funds": {"Dash": {"product_key_hint": "dash_super_simplifier",
                              "latest_pds": "Retail Funds/Dash/20261001-x.pdf",
                              "latest_pds_date": "2026-10-01"}}}
    old = {"name": "DASH Super Simplifier", "as_at": "2024-12-18"}
    assert "newer PDS dated 2026-10-01" in cf.pds_currency_warning("dash_super_simplifier", old, idx)
    assert cf.pds_currency_warning("dash_super_simplifier", {**old, "as_at": "2026-10-01"}, idx) is None
    assert cf.pds_currency_warning("hub24_super_choice", old, idx) is None


def test_bundled_dash_fees_match_oct_2026_pds():
    p = cf.load_products()["dash_super_simplifier"]
    assert p["as_at"] == "2026-10-01"
    assert p["admin_tiers"] == [{"up_to": 500000, "rate": 0.00352}]
    assert p["expense_recovery_pct"] == 0.00138          # 0.05% expense recovery + 0.088% excess admin
    bal = 50_000
    admin = 0.00352 * bal + p["expense_recovery_pct"] * bal
    assert round(admin, 2) == 245.00                       # PDS example: 0.49% of $50,000 (+ $30 cash fee = $275)
    idx = json.loads(cf.PDS_INDEX_FILE.read_text(encoding="utf-8"))
    assert cf.pds_currency_warning("dash_super_simplifier", p, idx) is None
