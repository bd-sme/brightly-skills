"""Guards the bundled 'Asset Allocation Tables Risk Profile vs Recommended.xlsx'.

The SOA's {{RiskAllocationTable}} is read from each sheet's formatted block (the columns
under 'Variance') using Excel's cached values. If that block is typed in rather than linked
to the sheet's input column, it goes stale when the model portfolios are rebalanced (this
happened to 'SAA High Gr' until the Dec 2026 refresh), and if the workbook is saved by a
tool that drops cached values, every figure reads as blank.
"""
import os
import sys

import pytest
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "newsoatool"))

from build_risk_allocation import SHEET_MAP, read_allocation  # noqa: E402

XLSX = os.path.join(ROOT, "newsoatool", "Asset Allocation Tables Risk Profile vs Recommended.xlsx")
PLATFORM = {"SAA": "Pearl Lite", "DAA": "Pearl X", "Plus": "Pearl Plus"}
INPUT_LABELS = {  # label in the formatted block -> label prefix in the input column A
    "Cash": "Cash", "Fixed Income": ("Fixed Income", "Income", "AU Fixed"),
    "Australian Equities": "AU Equities", "International Equities": "Int'l Equities",
    "Property": "Property", "Alternatives": "Alternatives",
}


def _inputs(sheet):
    """Recommendation figures as entered in the sheet's input columns (A label, C value)."""
    ws = load_workbook(XLSX, data_only=True)[sheet]
    out = {}
    for row in ws.iter_rows(min_row=1, max_row=10, max_col=3, values_only=True):
        label = str(row[0] or "").replace("\xa0", " ").strip()
        if label and isinstance(row[2], (int, float)):
            out.setdefault(label, 0.0)
            out[label] += row[2]
    return out


@pytest.mark.parametrize("key", sorted(SHEET_MAP), ids=lambda k: f"{k[0]}-{k[1]}")
def test_table_reads_and_totals_100(key):
    prefix, model = key
    alloc = read_allocation(PLATFORM[prefix], model, XLSX)
    assets = [r for r in alloc["rows"] if r["kind"] == "asset"]
    assert len(assets) == 6
    for r in alloc["rows"]:
        if r["kind"] != "group":
            assert r["rec"] is not None and r["var"] is not None, (alloc["sheet"], r)
    assert sum(r["rec"] for r in assets) == pytest.approx(1.0, abs=1e-6)


@pytest.mark.parametrize("key", sorted(SHEET_MAP), ids=lambda k: f"{k[0]}-{k[1]}")
def test_display_block_matches_inputs(key):
    prefix, model = key
    alloc = read_allocation(PLATFORM[prefix], model, XLSX)
    if alloc["sheet"] == "DAA High Growth":
        pytest.skip("two-stage sheet (ProductRex output + modified classes); totals checked above")
    inputs = _inputs(alloc["sheet"])
    for r in alloc["rows"]:
        if r["kind"] != "asset":
            continue
        wanted = INPUT_LABELS[r["asset"]]
        wanted = wanted if isinstance(wanted, tuple) else (wanted,)
        src = sum(v for k, v in inputs.items() if k.startswith(wanted))
        assert r["rec"] == pytest.approx(src, abs=1e-6), (alloc["sheet"], r["asset"])


@pytest.mark.parametrize("key", sorted(SHEET_MAP), ids=lambda k: f"{k[0]}-{k[1]}")
def test_display_recommendation_is_linked(key):
    """Recommendation cells in the formatted block must be formulas, not typed numbers,
    so a rebalance only has to change the input column."""
    sheet = SHEET_MAP[key]
    ws = load_workbook(XLSX)[sheet]
    hdr = next(c for row in ws.iter_rows() for c in row
               if isinstance(c.value, str) and c.value.strip() == "Variance")
    rec_col, label_col = hdr.column - 1, hdr.column - 3
    for r in range(hdr.row + 1, ws.max_row + 1):
        label = str(ws.cell(r, label_col).value or "").strip()
        val = ws.cell(r, rec_col).value
        if label in INPUT_LABELS:
            assert isinstance(val, str) and val.startswith("="), (sheet, label, val)


@pytest.mark.parametrize("key", sorted(SHEET_MAP), ids=lambda k: f"{k[0]}-{k[1]}")
def test_narrative_quotes_recommended_split(key):
    """The strategy paragraph describes the recommended portfolio, so its growth/defensive
    figures must be the Recommendation column's, matching the table (22 Dec 2026)."""
    import build_risk_allocation as bra
    platform = {"SAA": "Pearl Lite", "DAA": "Pearl X", "Plus": "Pearl Plus"}[key[0]]
    alloc = bra.read_allocation(platform, key[1], str(XLSX))
    defensive = 100 * next(r["rec"] for r in alloc["rows"] if r["kind"] == "subtotal")
    text = bra.model_strategy_narrative(key[1], alloc)
    assert (f"{100 - defensive:.0f}% growth assets and {defensive:.0f}% defensive assets") in text


def test_lite_high_conviction_reads_89_11():
    import build_risk_allocation as bra
    alloc = bra.read_allocation("Pearl Lite", "High Conviction", str(XLSX))
    assert "89% growth assets and 11% defensive assets" in bra.model_strategy_narrative("High Conviction", alloc)
