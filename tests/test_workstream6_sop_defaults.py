#!/usr/bin/env python3
"""
Acceptance test for Workstream 6c (2026-09-02) — aligning extract_ff_inputs.py
with what inscalc/SKILL.md already documents:

  1. years_income_to_leave_family: a blank/non-numeric Insurance Inputs cell (a
     real-world shape — the paraplanner typed "no" for the Lange case) must
     default to 1 year per the inscalc SOP, not 0 — 0 silently zeroes the Life
     DIME's income-replacement component even for a client with dependants.
  2. ip_benefit_period: a blank manual cell must render "NOT CONFIRMED", never
     silently default to "To age 65" (which zeroes the TPD income component
     under a different rule) — and the SOA draft must render this as an orange
     adviser-sign-off flag, not plain text.

Whitfield's fixture models both shapes directly (case.py's needs_calculator:
years_income_to_leave_family="no"; the manual IP-benefit-period cell is never
populated at all).

Run: python3 tests/test_workstream6_sop_defaults.py
"""
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
FF_INPUTS = WHITFIELD / "Brightly" / "Marcus Whitfield_ff_inputs.json"


def test_years_income_defaults_to_one(failures):
    if not FF_INPUTS.exists():
        failures.append(f"{FF_INPUTS} not found — run "
                         f"tests/fixtures/synthetic/generate_synthetic_case.py first")
        return
    data = json.loads(FF_INPUTS.read_text(encoding="utf-8"))
    if data["inputs"].get("years_income_to_leave_family") != 1:
        failures.append(f"expected years_income_to_leave_family=1 (SOP default) "
                         f"for a non-numeric cell ('no'), got: "
                         f"{data['inputs'].get('years_income_to_leave_family')!r}")
    if not data["flags"].get("years_income_to_leave_family_defaulted"):
        failures.append("expected years_income_to_leave_family_defaulted=True to be logged")


def test_ip_benefit_period_not_confirmed(failures):
    if not FF_INPUTS.exists():
        failures.append(f"{FF_INPUTS} not found")
        return
    data = json.loads(FF_INPUTS.read_text(encoding="utf-8"))
    if data["inputs"].get("ip_benefit_period") != "NOT CONFIRMED":
        failures.append(f"expected ip_benefit_period='NOT CONFIRMED' for a blank "
                         f"manual cell, got: {data['inputs'].get('ip_benefit_period')!r}")
    if data["flags"].get("ip_benefit_period_confirmed") is not False:
        failures.append("expected ip_benefit_period_confirmed=False to be logged")


def test_needs_analysis_table_renders_not_confirmed_in_orange(failures):
    """Whitfield's real generated draft never gets a real inscalc results JSON at
    all (the needs calculator is deliberately left stale — a separate, already-
    documented gap), so the Needs Analysis table is never inserted into its actual
    SOA draft. This exercises the table-builder function directly instead, using
    Whitfield's own resolved ip_benefit_period ("NOT CONFIRMED") — the same value
    a real inscalc run would have produced had it completed."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    synthetic_ins = {
        "life": {"strategy_a_dime": {"cover_required": 500000}},
        "tpd": {"strategy_a_needs": {"cover_required": 500000}},
        "ip": {
            "recommended_monthly_benefit_gross": 5000,
            "recommended_benefit_period": "NOT CONFIRMED",
        },
        "strategy_a": {
            "life_recommended": 500000,
            "tpd_recommended": 500000,
            "ip_monthly_gross": 5000,
            "ip_benefit_period": "NOT CONFIRMED",
        },
    }
    els = soatool.build_needs_analysis_table_elements(synthetic_ins)
    if not els:
        failures.append("expected build_needs_analysis_table_elements() to return a table")
        return
    from docx.oxml.ns import qn
    tbl = els[0]
    found = False
    for tr in tbl.iter(qn("w:tr")):
        cells_text = ["".join(t.text or "" for t in tc.iter(qn("w:t")))
                      for tc in tr.iter(qn("w:tc"))]
        if not any("NOT CONFIRMED" in t for t in cells_text):
            continue
        found = True
        for color_el in tr.iter(qn("w:color")):
            val = (color_el.get(qn("w:val")) or "").upper()
            if val != "C05000":
                failures.append(f"expected the NOT CONFIRMED row's colour to be "
                                 f"C05000 (adviser-review orange), got {val!r}")
    if not found:
        failures.append("expected a 'NOT CONFIRMED' row in the Needs Analysis table")


def main():
    failures = []
    test_years_income_defaults_to_one(failures)
    test_ip_benefit_period_not_confirmed(failures)
    test_needs_analysis_table_renders_not_confirmed_in_orange(failures)

    if failures:
        print("FAIL: Workstream 6c SOP-defaults acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6c SOP-defaults acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
