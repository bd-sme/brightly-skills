#!/usr/bin/env python3
"""
Regression test (2026-09-28, Omri Roets) for a false-positive V1_EXCEL_ERROR
HARD FAIL in validate_inscalc.py.

_find_excel_errors() recursively scans every string anywhere in the results/
ff_inputs JSON for an Excel error substring (#VALUE!, #REF!, etc). This
includes "overrides_applied" -- the human-authored audit trail written by
extract_ff_inputs.py's overrides.json mechanism ({field, value, who, date,
reason}) -- whose free-text "reason" naturally quotes the very anomaly it's
correcting, e.g. "the manual cell was a raw Excel #VALUE! error, so ...".

Scanning that prose as if it were live calculator data produced a false
positive: an override written specifically to FIX a real #VALUE! problem
caused the gate to HARD FAIL by finding the error's own name inside the
override's own explanation, blocking the run entirely on a correction that
had already been made.

Fixed by skipping the "overrides_applied" subtree in the recursive scan.

Run: python3 tests/test_validate_inscalc_override_reason_excel_error_false_positive.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))
import validate_inscalc as v  # noqa: E402


def test_override_reason_mentioning_excel_error_not_flagged(failures):
    ff_inputs = {
        "meta": {"ff_path": "x.xlsx"},
        "inputs": {"existing_ip_monthly": 0},
        "flags": {},
        "overrides_applied": [
            {
                "field": "existing_ip_monthly",
                "value": 0,
                "who": "SME",
                "date": "2026-09-28",
                "reason": "the manual Insurance Inputs cell was a raw Excel #VALUE! error, "
                          "so this overrides it to the correct no-retention default of $0.",
            }
        ],
    }
    hits = v._find_excel_errors(ff_inputs)
    if hits:
        failures.append(f"expected no Excel-error hits from override audit-trail prose, got: {hits!r}")


def test_genuine_excel_error_in_inputs_still_caught(failures):
    """Regression guard: a REAL error in the actual inputs data must still fire."""
    ff_inputs = {
        "meta": {"ff_path": "x.xlsx"},
        "inputs": {"existing_ip_monthly": "#VALUE!"},
        "flags": {},
        "overrides_applied": [],
    }
    hits = v._find_excel_errors(ff_inputs)
    if not hits:
        failures.append("expected a genuine #VALUE! in inputs to still be caught")


def test_genuine_excel_error_in_results_still_caught(failures):
    results = {"life": {"strategy_a_dime": {"cover_required": "#REF!"}}}
    hits = v._find_excel_errors(results)
    if not hits:
        failures.append("expected a genuine #REF! in results to still be caught")


def test_full_gate_passes_with_override_reason_quoting_error(failures):
    """End-to-end: check() must not HARD FAIL solely because an override's
    reason text quotes the error it corrected."""
    results = {
        "inputs": {},
        "life": {"strategy_a_dime": {"in_scope": False, "cover_required": 0,
                                      "documented_target_note": "",
                                      "income_replacement_years_override": 0}},
        "tpd": {"strategy_a_needs": {"in_scope": False, "cover_required": 0,
                                      "documented_target_note": "",
                                      "income_replacement_years_override": 0}},
        "strategy_a": {"life_in_scope": False, "tpd_in_scope": False, "ip_in_scope": True,
                        "life_recommended": 0, "tpd_recommended": 0, "ip_monthly_gross": 12542},
        "ip": {"ip_benefit_period": "To age 65"},
        "strategy_b": {},
    }
    ff_inputs = {
        "inputs": {"existing_ip_monthly": 0, "children_ages": []},
        "overrides_applied": [
            {"field": "existing_ip_monthly", "value": 0, "who": "SME", "date": "2026-09-28",
             "reason": "the manual cell was a raw Excel #VALUE! error, so this overrides it."}
        ],
    }
    gate = v.check(results, ff_inputs)
    if gate.status == "FAIL":
        fail_flags = [f for f in gate.flags if f["severity"] == "FAIL"]
        failures.append(f"expected no HARD FAIL, got: {fail_flags!r}")


def main():
    failures = []
    test_override_reason_mentioning_excel_error_not_flagged(failures)
    test_genuine_excel_error_in_inputs_still_caught(failures)
    test_genuine_excel_error_in_results_still_caught(failures)
    test_full_gate_passes_with_override_reason_quoting_error(failures)

    if failures:
        print("FAIL: validate_inscalc override-reason Excel-error false-positive acceptance tests",
              file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: validate_inscalc override-reason Excel-error false-positive acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
