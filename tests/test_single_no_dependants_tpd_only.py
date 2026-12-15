#!/usr/bin/env python3
"""
Regression test (2026-10-19, Ethan Shaw): for a single client with no dependants
the flat 5 years of income replacement applies to TPD only, and Life is lifted
to the TPD figure because linked TPD cannot exceed Life.

  1. extract_ff_inputs.single_no_dependants() only fires on a clear Fact Finder
     (unpartnered marital status, "No" other dependants, no child ages).
  2. build_strategy_ab() lifts Life (A and B) to TPD and records the uplift.
  3. validate_inscalc V9 accepts the uplifted Life figure.

Run: python3 tests/test_single_no_dependants_tpd_only.py
"""
import sys
from pathlib import Path

import pandas as pd

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))
sys.path.insert(0, str(REPO_ROOT / "shared"))

import extract_ff_inputs as efi  # noqa: E402
import extract_results as er  # noqa: E402
import validate_inscalc as vi  # noqa: E402


def _ff(marital, other_deps):
    rows = [["", ""] for _ in range(60)]
    rows[44] = ["Marital Status", marital]
    rows[51] = ["Do you have any dependants other than your spouse?", other_deps]
    return pd.DataFrame(rows)


def test_single_no_dependants(failures):
    cases = [
        (_ff("single", "No"), [], True, "single, no dependants"),
        (_ff("Divorced ", "no"), [], True, "divorced, no dependants"),
        (_ff("single", "Yes"), [], False, "single with other dependants"),
        (_ff("single", "No"), [13], False, "single with a child age"),
        (_ff("married", "No"), [], False, "married"),
        (_ff("de facto", "No"), [], False, "de facto"),
        (_ff("", "No"), [], False, "marital status blank"),
        (_ff("single", ""), [], False, "dependants question blank"),
        (None, [], False, "no Fact Finder sheet"),
    ]
    for ff, ages, want, why in cases:
        got = efi.single_no_dependants(ff, ages)
        if got != want:
            failures.append(f"single_no_dependants ({why}): got {got}, expected {want}")


def _strategy(life_a, tpd_a, life_b, tpd_b, **scope):
    return er.build_strategy_ab(life_a, tpd_a, 0, 0, "30 days", "To age 65",
                                life_b, tpd_b, 100000, **scope)


def test_life_lifted_to_tpd(failures):
    sa, sb = _strategy(250000, 600000, 150000, 180000)
    if (sa["life_recommended"], sa["life_assessed_need"], sa["life_linked_uplift_to_tpd"]) != (600000, 250000, 350000):
        failures.append(f"Strategy A Life not lifted to TPD: {sa}")
    if (sb["life"]["sum_insured"], sb["life"]["linked_uplift_to_tpd"]) != (180000, 30000):
        failures.append(f"Strategy B Life not lifted to TPD: {sb['life']}")

    sa, _ = _strategy(800000, 600000, 150000, 100000)
    if (sa["life_recommended"], sa["life_linked_uplift_to_tpd"]) != (800000, 0):
        failures.append(f"Life above TPD must be unchanged: {sa}")

    sa, _ = _strategy(250000, 600000, 150000, 180000, life_in_scope=False)
    if sa["life_recommended"] != 0 or sa["life_linked_uplift_to_tpd"] != 0:
        failures.append(f"out-of-scope Life must stay $0 (standalone TPD): {sa}")


def test_v9_accepts_uplift(failures):
    sa, sb = _strategy(250000, 600000, 150000, 180000)
    results = {
        "inputs": {},
        "life": {"strategy_a_dime": {"cover_required": 250000}},
        "tpd": {"strategy_a_needs": {"cover_required": 600000}},
        "strategy_a": sa, "strategy_b": sb,
    }
    codes = [f["code"] for f in vi.check(results).flags]
    if "V9_LIFE_REC_MISMATCH" in codes:
        failures.append("V9 fired on a Life figure lifted to the linked TPD need")
    results["strategy_a"] = dict(sa, life_recommended=900000)
    codes = [f["code"] for f in vi.check(results).flags]
    if "V9_LIFE_REC_MISMATCH" not in codes:
        failures.append("V9 must still fire when Life matches neither its own need nor TPD")


def main():
    failures = []
    test_single_no_dependants(failures)
    test_life_lifted_to_tpd(failures)
    test_v9_accepts_uplift(failures)
    if failures:
        print("FAIL: single/no-dependants TPD-only tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: single/no-dependants TPD-only tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
