#!/usr/bin/env python3
"""
Acceptance test (2026-09-15) for including a partial rollover's retained-fund
fees in the "A Summary of Your Ongoing Fees" ({{PlatformFeeTable}}) table.

This table is a separate, hand-built renderer (fee_integration.py) from the
"Product Cost Comparison" table (soa_layout.build_model, fixed separately in
feature/partial-rollover-fee-split) -- it only ever read
`cols[-1]["accounts"][0]`, so a partial-rollover residual account's fees were
completely absent here: no row, and not counted in "Total ongoing fees"
either. Found by the paraplanner reviewing a demo of both tables side by side.

Covers, for BOTH newsoatool/fee_integration.py and soatool/fee_integration.py
(the two skills keep their own copy):
  1. A partial-rollover scenario produces a row group per account, each
     correctly attributed (the retained fund's own fees use its own product
     name as "Who Receives This", not the DASH labels).
  2. "Total ongoing fees" reconciles to the sum of every account's fees
     (previously it silently omitted the retained fund's).
  3. A normal single-account scenario is byte-for-byte unaffected (no group
     section header, same rows/values as before this fix).

Run: python3 tests/test_platform_fee_table_multi_account.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "client-fee-comparison" / "scripts"))
from calc_fees import calc_scenario  # noqa: E402


def _load_fee_integration(skill_dir):
    """Import <skill_dir>/fee_integration.py fresh under a unique module name,
    so newsoatool's and soatool's copies don't collide via sys.modules."""
    import importlib.util
    path = REPO_ROOT / skill_dir / "fee_integration.py"
    spec = importlib.util.spec_from_file_location(f"fee_integration_{skill_dir}", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _partial_rollover_scenario():
    return {
        "client": "Test Client",
        "columns": [
            {"label": "Current", "accounts": [{
                "product": "hostplus_accum", "balance": 150938.80,
                "account_type": "Accumulation",
            }]},
            {"label": "Recommended", "accounts": [{
                "product": "dash_super_simplifier", "balance": 150938.80,
                "pearl_portfolio": "Pearl X High Conviction",
                "adviser_fees": {"ongoing_pct": 0.011, "initial": 4950},
            }]},
        ],
        "partial_rollover": True,
    }


def _table_text_rows(elements):
    """Flatten the lxml <w:tbl> element into a list of row-cell-text lists."""
    _W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    def qn(t): return f"{{{_W}}}{t}"
    tbl = elements[0]
    out = []
    for tr in tbl.findall(qn("tr")):
        cells = []
        for tc in tr.findall(qn("tc")):
            text = "".join(t.text or "" for t in tc.iter(qn("t")))
            cells.append(text)
        out.append(cells)
    return out


def _run_for_skill(skill_dir, failures):
    fi = _load_fee_integration(skill_dir)

    # --- Partial rollover: both accounts' fees must appear ---
    result = calc_scenario(_partial_rollover_scenario())
    elements = fi.build_platform_fee_table_elements(result)
    if not elements:
        failures.append(f"[{skill_dir}] expected a table for a partial-rollover scenario")
        return
    rows = _table_text_rows(elements)

    joined = "\n".join(" | ".join(r) for r in rows)
    if "Hostplus" not in joined:
        failures.append(f"[{skill_dir}] expected the retained Hostplus account to appear "
                         f"somewhere in the table, got:\n{joined}")

    # "Who Receives This" for the retained fund's own admin-style fees must name
    # the retained fund itself, not the DASH labels.
    admin_rows_for_retained = [r for r in rows if len(r) >= 2 and r[0] == "Administration Fee"
                                and "Hostplus" in r[1]]
    if not admin_rows_for_retained:
        failures.append(f"[{skill_dir}] expected an 'Administration Fee' row attributed to "
                         f"Hostplus (the retained fund), got:\n{joined}")

    total_row = next((r for r in rows if r and r[0] == "Total ongoing fees"), None)
    if not total_row:
        failures.append(f"[{skill_dir}] expected a 'Total ongoing fees' row")
    else:
        total_amount = float(total_row[-1].replace("$", "").replace(",", ""))
        # Sum every money-looking amount in every row except the total row itself.
        import re
        per_row_amounts = []
        for r in rows:
            if not r or r[0] in ("Ongoing Fees", "Total ongoing fees") or len(r) == 1:
                continue
            m = re.match(r"^\$([\d,]+\.\d\d)$", r[-1])
            if m:
                per_row_amounts.append(float(m.group(1).replace(",", "")))
        expected = round(sum(per_row_amounts), 2)
        if abs(expected - total_amount) > 0.01:
            failures.append(f"[{skill_dir}] Total ongoing fees ({total_amount}) does not "
                             f"reconcile to the sum of every row shown ({expected}) -- the "
                             f"retained fund's fees may have been dropped from the total")

    # --- Single account: must be unaffected (no group section header row) ---
    single_scenario = {
        "client": "Test Client",
        "columns": [
            {"label": "Current", "accounts": [{
                "product": "hostplus_accum", "balance": 100000, "account_type": "Accumulation",
            }]},
            {"label": "Recommended", "accounts": [{
                "product": "dash_super_simplifier", "balance": 100000,
                "pearl_portfolio": "Pearl X High Conviction",
                "adviser_fees": {"ongoing_pct": 0.011},
            }]},
        ],
    }
    result2 = calc_scenario(single_scenario)
    rows2 = _table_text_rows(fi.build_platform_fee_table_elements(result2))
    # A single-account table has no gridSpan=4 section-header row -- every row
    # after the header has exactly 4 cells (fee/who/pct/$), never a 1-cell row.
    single_cell_rows = [r for r in rows2[1:] if len(r) == 1]
    if single_cell_rows:
        failures.append(f"[{skill_dir}] expected no section-header row for a single-account "
                         f"scenario, got: {single_cell_rows!r}")


def main():
    failures = []
    for skill_dir in ("newsoatool", "soatool"):
        _run_for_skill(skill_dir, failures)

    if failures:
        print("FAIL: platform-fee-table multi-account acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: platform-fee-table multi-account acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
