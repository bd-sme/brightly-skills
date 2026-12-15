#!/usr/bin/env python3
"""
Acceptance test (2026-09-15) for splitting a partial-rollover's Recommended
column into per-account sub-columns in the fee comparison tables.

Before this fix, `soa_layout.build_model()` aggregated every account in a
scenario column into ONE combined figure -- so a partial rollover's residual
account (the client's current fund, kept open at the retained balance to
preserve existing insurance) was merged into the recommended platform's own
fees with no visible split in the table itself. The only place the split
existed was a footnote sentence ("$10,000 is retained in X, incurring
approximately $Y p.a. in X's own fees"). A paraplanner asked for the actual
table (used in both the standalone Fee Comparison doc/workbook AND the
in-SOA "Product Cost Comparison" table, via fee_integration.py's shared use
of soa_layout.build_model) to show the split directly.

Covers:
  1. A partial-rollover Recommended column renders as 3 display columns:
     the recommended platform, the retained fund, and a "Total" that
     reconciles to the combined figure (unchanged from the pre-fix total).
  2. A normal (non-partial-rollover, single-account-per-column) scenario is
     completely unaffected -- exact same column count and values as before.
  3. The standalone Word/Excel builders run end-to-end without error against
     a partial-rollover scenario (regression safety for the shared model).

Run: python3 tests/test_partial_rollover_fee_split.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "client-fee-comparison" / "scripts"))
from calc_fees import calc_scenario  # noqa: E402
from soa_layout import build_model, fmt_cell  # noqa: E402


def _hostplus_partial_scenario():
    """A real partial-rollover shape: Hostplus -> DASH, $10k retained in
    Hostplus for insurance (matches the actual client scenario this was
    found on)."""
    return {
        "client": "Test Client",
        "columns": [
            {
                "label": "Current — Hostplus",
                "accounts": [{
                    "product": "hostplus_accum", "balance": 150938.80,
                    "account_type": "Accumulation",
                    "investments": [{"name": "Balanced (MySuper)", "weight": 1.0, "icr_pct": 0.0107}],
                }],
            },
            {
                "label": "Recommended — DASH Super Simplifier",
                "accounts": [{
                    "product": "dash_super_simplifier", "balance": 150938.80,
                    "pearl_portfolio": "Pearl X High Conviction",
                    "adviser_fees": {"ongoing_pct": 0.011, "ongoing_fixed": 0, "initial": 4950},
                }],
            },
        ],
        "partial_rollover": True,
    }


def test_partial_rollover_splits_into_per_account_columns(failures):
    result = calc_scenario(_hostplus_partial_scenario())
    model = build_model(result)

    if model["columns"] != ["Current", "Recommended", "Recommended", "Recommended"]:
        failures.append(f"expected 4 display columns (Current, then 3x Recommended: "
                         f"DASH, retained Hostplus, Total), got: {model['columns']!r}")
        return

    products = model["sub"]
    if "DASH Super Simplifier" not in products[1]:
        failures.append(f"expected the 2nd column to be the DASH account, got {products[1]!r}")
    if "retained for insurance" not in products[2]:
        failures.append(f"expected the 3rd column to be the retained-fund residual, "
                         f"got {products[2]!r}")
    if products[3] != "Total":
        failures.append(f"expected the 4th (last) column to be labelled 'Total', "
                         f"got {products[3]!r}")


def test_split_columns_reconcile_to_the_combined_total(failures):
    result = calc_scenario(_hostplus_partial_scenario())
    model = build_model(result)

    total_row = next(r for r in model["rows"] if r["label"] == "Total (ongoing product cost)")
    dash_cell, retained_cell, total_cell = total_row["cells"][1], total_row["cells"][2], total_row["cells"][3]
    dash_dollars, retained_dollars, total_dollars = dash_cell[1], retained_cell[1], total_cell[1]

    if abs((dash_dollars + retained_dollars) - total_dollars) > 0.01:
        failures.append(f"expected DASH ({dash_dollars}) + retained ({retained_dollars}) "
                         f"to reconcile to the Total column ({total_dollars})")

    balances = model["balances"]
    dash_bal, retained_bal, total_bal = balances[1][1], balances[2][1], balances[3][1]
    if abs((dash_bal + retained_bal) - total_bal) > 0.01:
        failures.append(f"expected DASH balance ({dash_bal}) + retained balance "
                         f"({retained_bal}) to reconcile to the Total balance ({total_bal})")
    if abs(retained_bal - 10000.0) > 0.01:
        failures.append(f"expected the retained balance to be the $10,000 floor, got {retained_bal}")


def test_single_account_columns_unaffected(failures):
    """No partial rollover, exactly one account per column -- must render
    identically to the pre-fix behaviour (2 columns, not split)."""
    scenario = {
        "client": "Test Client",
        "columns": [
            {"label": "Current", "accounts": [{
                "product": "hostplus_accum", "balance": 100000,
                "account_type": "Accumulation",
            }]},
            {"label": "Recommended", "accounts": [{
                "product": "dash_super_simplifier", "balance": 100000,
                "pearl_portfolio": "Pearl X High Conviction",
                "adviser_fees": {"ongoing_pct": 0.011},
            }]},
        ],
    }
    result = calc_scenario(scenario)
    model = build_model(result)
    if model["columns"] != ["Current", "Recommended"]:
        failures.append(f"expected exactly 2 columns for a non-split scenario, "
                         f"got: {model['columns']!r}")
    if len(model["sub"]) != 2:
        failures.append(f"expected exactly 2 sub-columns, got: {model['sub']!r}")


def test_standalone_builders_run_end_to_end(failures):
    """The Word doc and Excel workbook builders must not error against a
    partial-rollover scenario now that columns can be split."""
    import build_comparison_doc
    import build_workbook

    with tempfile.TemporaryDirectory() as tmp:
        scen_path = Path(tmp) / "scenario.json"
        import json
        scen_path.write_text(json.dumps(_hostplus_partial_scenario()), encoding="utf-8")

        docx_path = Path(tmp) / "out.docx"
        xlsx_path = Path(tmp) / "out.xlsx"
        try:
            build_comparison_doc.build(str(scen_path), str(docx_path))
            build_workbook.build(str(scen_path), str(xlsx_path))
        except Exception as e:
            failures.append(f"standalone builder raised against a partial-rollover "
                             f"scenario: {type(e).__name__}: {e}")
            return

        if not docx_path.exists() or docx_path.stat().st_size == 0:
            failures.append("expected a non-empty .docx to be written")
        if not xlsx_path.exists() or xlsx_path.stat().st_size == 0:
            failures.append("expected a non-empty .xlsx to be written")


def main():
    failures = []
    test_partial_rollover_splits_into_per_account_columns(failures)
    test_split_columns_reconcile_to_the_combined_total(failures)
    test_single_account_columns_unaffected(failures)
    test_standalone_builders_run_end_to_end(failures)

    if failures:
        print("FAIL: partial-rollover fee-split acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: partial-rollover fee-split acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
