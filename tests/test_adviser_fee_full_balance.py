#!/usr/bin/env python3
"""
Regression test (2026-11-02), owner decision: on a partial rollover the ongoing adviser
service fee is charged on the FULL balance being advised on — including the amount kept
in the old fund for insurance — exactly as the fee agreement and the SOA's service-fee
table state.

Before: the fee comparison charged 1.1% on the rolled (DASH) amount only, so its dollar
figure disagreed with the fee agreement. A hand-added `ongoing_fixed` top-up made the
dollars agree but then showed the adviser fee as 1.15% (fee ÷ DASH balance) next to a
1.10% total — flagged by the QA check on a real SOA.

Now the fee and its percentage both use the full balance (1.10%), and a fixed fee on a
partial rollover prints a warning so an old top-up isn't silently double-counted.

Run: python3 tests/test_adviser_fee_full_balance.py
"""
import contextlib
import io
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "client-fee-comparison" / "scripts"))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
from calc_fees import calc_scenario  # noqa: E402
from soa_layout import build_model, fmt_cell  # noqa: E402

BALANCE, RETAINED, RATE = 233_866.10, 10_000.0, 0.011


def _scenario(fixed=0.0):
    return {
        "client": "Test Client",
        "partial_rollover": {"retention_floor": RETAINED},
        "columns": [
            {"label": "Current — Hostplus", "accounts": [{
                "product": "hostplus_accum", "balance": BALANCE, "account_type": "Accumulation",
                "investments": [{"name": "Balanced (MySuper)", "weight": 1.0, "icr_pct": 0.0107}]}]},
            {"label": "Recommended — DASH Super Simplifier", "accounts": [{
                "product": "dash_super_simplifier", "balance": BALANCE,
                "pearl_portfolio": "Pearl X High Conviction",
                "adviser_fees": {"ongoing_pct": RATE, "ongoing_fixed": fixed, "initial": 0}}]},
        ],
    }


def test_fee_charged_on_full_balance(failures):
    res = calc_scenario(_scenario())
    dash = res["columns"][-1]["accounts"][0]
    want = round(RATE * BALANCE, 2)                       # $2,572.53
    if dash["adviser"]["ongoing"] != want:
        failures.append(f"adviser fee {dash['adviser']['ongoing']} != 1.1% of the full balance {want}")
    if abs(dash["balance"] - (BALANCE - RETAINED)) > 0.01:
        failures.append("the $10,000 retained must still be carved out of the DASH balance")


def test_tables_show_the_agreed_rate(failures):
    res = calc_scenario(_scenario())
    row = [r for r in build_model(res)["rows"] if r["label"] == "Ongoing Adviser Service Fee"][0]
    shown = [fmt_cell(c) for c in row["cells"] if c and c[1]]
    if not shown or any("1.10%" not in s for s in shown):
        failures.append(f"product table adviser fee should read 1.10%: {shown}")
    import fee_integration as fi
    from docx.oxml.ns import qn
    tbl = fi.build_platform_fee_table_elements(res)[0]
    rows = [["".join(t.text or "" for t in tc.iter(qn("w:t"))) for tc in tr.iter(qn("w:tc"))]
            for tr in tbl.iter(qn("w:tr"))]
    adv = [r for r in rows if r and r[0] == "Ongoing Adviser Service Fee"]
    if not adv or adv[0][2] != "1.10% p.a.":
        failures.append(f"platform fee table adviser row should read 1.10% p.a.: {adv}")


def test_fixed_fee_on_partial_rollover_warns(failures):
    err = io.StringIO()
    with contextlib.redirect_stderr(err):
        calc_scenario(_scenario(fixed=110.0))
    if "fixed ongoing adviser fee of $110.00" not in err.getvalue():
        failures.append("a fixed adviser fee on a partial rollover should print a warning")


def main():
    failures = []
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
