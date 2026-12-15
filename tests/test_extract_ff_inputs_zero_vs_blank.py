#!/usr/bin/env python3
"""
Acceptance test (2026-09-16) for two related extract_ff_inputs.py bugs found on
David Iacobucci, a purchased-book client whose Insurance Inputs sheet had never
been reviewed (every row still at its template default of 0):

  1. Zero-vs-blank ambiguity: is_numeric(0) is True, so a handful of fields
     (retirement_age, outstanding_mortgage, super_available_to_dependants) took
     the Insurance Inputs sheet's literal 0 at face value instead of falling
     back to the real Fact Finder figures ($230,000 mortgage, $33,019.39 super,
     age-70 target) -- current_age and annual_gross_income already had a >0
     guard from an earlier incident; this extends the same guard to the other
     fields where 0 is never a plausible genuine answer.
  2. Dependant-type matching: extract_children_ages() only matched the literal
     word "child" in the Fact Finder's dependant-type cell. David's Fact Finder
     records "Daughter " / "Son " instead, so his two dependent children (13
     and 14) were silently invisible to the calculator entirely -- zeroing the
     Life DIME's child-raising component and causing the no-dependant integrity
     checks to fire on a false premise.

Run: python3 tests/test_extract_ff_inputs_zero_vs_blank.py
"""
import subprocess
import sys
import json
import re
import shutil
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))
from extract_ff_inputs import extract_children_ages  # noqa: E402


def test_child_dependant_label_daughter_son(failures):
    """Direct unit test of the regex fix against a synthetic Fact Finder-shaped
    DataFrame using relationship labels instead of the word 'child'."""
    import pandas as pd
    rows = 60
    cols = 6
    data = [["" for _ in range(cols)] for _ in range(rows)]
    data[54] = ["Why are they dependant on you?", "Daughter ", "Why dependant?", "Son ", "Why dependant?", 0]
    data[55] = ["What are the ages of your dependants?", 13, "Ages of your dependants?", 14, "Ages of your dependants?", 0]
    ff = pd.DataFrame(data)
    ages = extract_children_ages(ff)
    if sorted(ages) != [13, 14]:
        failures.append(f"expected [13, 14] for Daughter/Son labels, got: {ages!r}")


def test_child_dependant_label_generic_word_still_works(failures):
    """Regression guard: the original 'Child' label must still work."""
    import pandas as pd
    rows = 60
    cols = 4
    data = [["" for _ in range(cols)] for _ in range(rows)]
    data[54] = ["Type", "Child", "Type", 0]
    data[55] = ["Age", 8, "Age", 0]
    ff = pd.DataFrame(data)
    ages = extract_children_ages(ff)
    if ages != [8]:
        failures.append(f"expected [8] for the generic 'Child' label, got: {ages!r}")


def test_child_dependant_label_stepchild(failures):
    import pandas as pd
    rows = 60
    cols = 2
    data = [["" for _ in range(cols)] for _ in range(rows)]
    data[54] = ["Type", "Stepdaughter"]
    data[55] = ["Age", 6]
    ff = pd.DataFrame(data)
    ages = extract_children_ages(ff)
    if ages != [6]:
        failures.append(f"expected [6] for 'Stepdaughter', got: {ages!r}")


def test_child_age_free_text_with_unit(failures):
    """2026-09-29, Trang Le: int(float(age_val)) alone rejects a clearly-answered
    free-text age ("13 years"), the exact same trap years_income_to_leave_family
    had -- her one dependent daughter was silently dropped entirely."""
    import pandas as pd
    rows = 60
    cols = 2
    data = [["" for _ in range(cols)] for _ in range(rows)]
    data[54] = ["Why dependant?", "Daughter "]
    data[55] = ["Ages of your dependants?", "13 years "]
    ff = pd.DataFrame(data)
    ages = extract_children_ages(ff)
    if ages != [13]:
        failures.append(f"expected [13] for a free-text '13 years' age, got: {ages!r}")


def test_non_child_dependant_not_miscounted(failures):
    """A dependant spouse/parent must never be counted as a child."""
    import pandas as pd
    rows = 60
    cols = 2
    data = [["" for _ in range(cols)] for _ in range(rows)]
    data[54] = ["Type", "Spouse"]
    data[55] = ["Age", 45]
    ff = pd.DataFrame(data)
    ages = extract_children_ages(ff)
    if ages:
        failures.append(f"expected no children for a 'Spouse' dependant, got: {ages!r}")


def _run_extract_on_whitfield_copy(overrides_in_insurance_inputs=None):
    """Run extract_ff_inputs.py against a copy of the Whitfield fixture, with a
    given Insurance Inputs row -> value patch applied first (to simulate a
    never-reviewed sheet at template defaults), and return the parsed inputs."""
    import openpyxl
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "whitfield.xlsx"
        shutil.copy(WHITFIELD / "Fact_Finder_Whitfield.xlsx", work)

        if overrides_in_insurance_inputs:
            wb = openpyxl.load_workbook(work)
            ws = wb["Insurance Inputs"]
            for row, val in overrides_in_insurance_inputs.items():
                ws.cell(row=row + 1, column=2, value=val)  # 1-indexed openpyxl vs 0-indexed pandas
            wb.save(work)

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
             str(work), "ws_zero_blank_test"],
            capture_output=True, text=True, encoding="utf-8",
        )
        m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not m:
            raise AssertionError(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:800]!r}\n"
                                 f"stderr: {proc.stderr[:800]!r}")
        return json.loads(m.group())


def test_zeroed_insurance_inputs_falls_back_to_fact_finder(failures):
    if not WHITFIELD.exists() or not (WHITFIELD / "Fact_Finder_Whitfield.xlsx").exists():
        failures.append("Whitfield fixture not found — skipping end-to-end fallback test")
        return
    try:
        data = _run_extract_on_whitfield_copy(overrides_in_insurance_inputs={
            2: 0,   # retirement age
            5: 0,   # partner gross income
            8: 0,   # outstanding mortgage
            10: 0,  # super available to dependants
        })
    except Exception as e:
        failures.append(f"end-to-end zero-vs-blank test raised: {e}")
        return

    inputs = data.get("inputs", {})
    if inputs.get("retirement_age") in (0, None):
        failures.append(f"expected retirement_age to fall back away from 0, got: "
                         f"{inputs.get('retirement_age')!r}")
    if inputs.get("outstanding_mortgage") in (0, 0.0, None):
        failures.append(f"expected outstanding_mortgage to fall back away from 0 "
                         f"(Whitfield has a real mortgage on file), got: "
                         f"{inputs.get('outstanding_mortgage')!r}")
    if inputs.get("partner_gross_income") in (0, 0.0, None):
        failures.append(f"expected partner_gross_income to fall back away from 0 "
                         f"(Whitfield has a real $175,000 spouse income on file; a zeroed "
                         f"Insurance Inputs sheet used to silently mask this -- 2026-09-23, "
                         f"Matthew Kerrigan, whose real $40,000 spouse income was zeroed the "
                         f"same way), got: {inputs.get('partner_gross_income')!r}")


def main():
    failures = []
    test_child_dependant_label_daughter_son(failures)
    test_child_dependant_label_generic_word_still_works(failures)
    test_child_dependant_label_stepchild(failures)
    test_child_age_free_text_with_unit(failures)
    test_non_child_dependant_not_miscounted(failures)
    test_zeroed_insurance_inputs_falls_back_to_fact_finder(failures)

    if failures:
        print("FAIL: extract_ff_inputs zero-vs-blank / dependant-label acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: extract_ff_inputs zero-vs-blank / dependant-label acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
