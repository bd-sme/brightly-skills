#!/usr/bin/env python3
"""
Regression test (2026-11-09, adviser request): the SOA holdings table keeps Platform Cash
at or above the DASH Super Simplifier minimum Cash Account balance — the greater of 2% of
the account or $2,000 (DASH PDS 1 Oct 2026) — and rebalances the other securities pro rata
to their model weights. Before, Platform Cash was simply invested x model weight (1.6% for
High Growth / High Conviction), e.g. $800 on a $50,000 rollover.

Run: python3 -m pytest tests/test_dash_minimum_platform_cash.py
"""
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import build_holdings as bh  # noqa: E402

# A High Growth-shaped model: three cash lines (Platform Cash 1.6%) + growth assets.
MODEL = [("BetaShares\xa0Australian High Interest Cash", 0.012), ("Platform Cash", 0.016),
         ("iShares Enhanced Cash", 0.012), ("Australian Shares A", 0.48), ("Global Shares B", 0.48)]


def _amounts(invested, model=MODEL):
    return dict(bh.allocate(model, invested))


@pytest.mark.parametrize("invested,cash", [
    (50_000, 2_000.00),      # 1.6% = $800  -> $2,000 floor
    (100_000, 2_000.00),     # 1.6% = $1,600 -> $2,000 (= 2%)
    (300_000, 6_000.00),     # 1.6% = $4,800 -> 2% = $6,000
])
def test_platform_cash_lifted_to_dash_minimum(invested, cash):
    a = _amounts(invested)
    assert a["Platform Cash"] == cash
    assert round(sum(a.values()), 2) == invested


def test_others_rebalanced_pro_rata_to_model_weights():
    a = _amounts(50_000)
    rest = 50_000 - 2_000
    other_w = 1 - 0.016
    assert a["Australian Shares A"] == pytest.approx(rest * 0.48 / other_w, abs=0.02)
    assert a["iShares Enhanced Cash"] == pytest.approx(rest * 0.012 / other_w, abs=0.02)
    # relative weights between non-cash holdings are unchanged
    assert a["Australian Shares A"] / a["iShares Enhanced Cash"] == pytest.approx(40, rel=1e-3)


def test_unchanged_when_model_cash_already_meets_minimum():
    model = [("Platform Cash", 0.048), ("Australian Shares A", 0.952)]   # Conservative-like
    a = _amounts(200_000, model)
    assert a["Platform Cash"] == 9_600.00          # 4.8% > max(2%, $2,000)
    assert a["Australian Shares A"] == 190_400.00


def test_tiny_balance_is_all_platform_cash():
    a = _amounts(1_500)
    assert a["Platform Cash"] == 1_500.00
    assert sum(a.values()) == 1_500.00


def test_table_uses_the_floor():
    els = bh.build_holdings_elements(MODEL, 60_000, "Full")
    text = "".join(t.text or "" for t in els[0].iter(bh._q("t")))
    assert "$2,000.00" in text                      # Platform Cash row
    assert "$960.00" not in text                    # the old 1.6% x $60,000
    assert "$60,000.00" in text                     # still reconciles to the balance


# ── Note under the table when Platform Cash was lifted (adviser wording, 2026-11-10) ──

def _table_and_note(model, invested, name="Pearl Lite High Conviction"):
    els = bh.build_holdings_elements(model, invested, "Full", model_name=name)
    note = "".join(t.text or "" for t in els[1].iter(bh._q("t"))) if len(els) > 1 else None
    return els, note


def test_note_matches_adviser_wording_for_2000_floor():
    model = [("Platform Cash", 0.008), ("Australian Shares A", 0.992)]
    _, note = _table_and_note(model, 30_259.17)
    assert note == (
        "*Note on cash: DASH Super Simplifier requires each account to hold a minimum Cash Account "
        "balance of the higher of $2,000 and 2% of the account balance. For your DASH account of "
        "$30,259.17 the minimum is $2,000.00, so Platform Cash has been set at $2,000.00 (6.61% of "
        "your DASH account) and the other holdings have been reduced proportionally. The Cash Account "
        "is used to pay platform fees and your advice fees, and a cash management fee of up to 1.50% "
        "p.a. applies to the Cash Account balance. As a result, your portfolio holds more cash, and "
        "fewer growth assets, than the Pearl Lite High Conviction model.")


def test_note_uses_2pct_minimum_on_large_balance():
    _, note = _table_and_note(MODEL, 300_000, "Pearl X High Growth")
    assert "the minimum is $6,000.00, so Platform Cash has been set at $6,000.00 (2.00% of your DASH account)" in note
    assert note.endswith("than the Pearl X High Growth model.")


def test_no_note_when_model_cash_already_meets_minimum():
    model = [("Platform Cash", 0.048), ("Australian Shares A", 0.952)]
    els, note = _table_and_note(model, 200_000)
    assert note is None and len(els) == 1


def test_model_display_name_never_saa_daa():
    assert bh.model_display_name("Pearl X (SAA)", "High Conviction") == "Pearl Lite High Conviction"
    assert bh.model_display_name("Pearl X (DAA)", "Balanced") == "Pearl X Balanced"
    assert bh.model_display_name("Pearl Plus", "Growth") == "Pearl Plus Growth"
