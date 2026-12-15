#!/usr/bin/env python3
"""
Regression test (2026-09-29, Trang Le) for years_income_to_leave_family
silently discarding a clearly-answered free-text cell.

The Insurance Inputs sheet's "Years of income to leave your family" field is
meant for a paraplanner to record however many years the client asked for.
is_numeric() rejects anything that isn't a bare number, so a paraplanner
naturally writing the client's own words ("3 years") fell through exactly
the same path as a genuinely unclear answer ("no", the Lange incident this
field's 1-year default was built for) and silently defaulted to 1 year --
discarding the client's explicit, specific request and understating the Life
DIME's income-replacement component.

A "no"-shaped answer has zero digits at all and must still default to 1
year; a "3 years"-shaped answer has a clear leading number and must use it.

Run: python3 tests/test_years_income_free_text.py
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


def _run_with_years_cell(value):
    import openpyxl
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "whitfield.xlsx"
        shutil.copy(WHITFIELD / "Fact_Finder_Whitfield.xlsx", work)
        wb = openpyxl.load_workbook(work)
        ws = wb["Insurance Inputs"]
        ws.cell(row=8, column=2, value=value)  # row 7 (0-idx) -> openpyxl row 8
        wb.save(work)

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
             str(work), "years_income_free_text_test"],
            capture_output=True, text=True, encoding="utf-8",
        )
        m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not m:
            raise AssertionError(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:800]!r}\n"
                                 f"stderr: {proc.stderr[:800]!r}")
        return json.loads(m.group())


def test_free_text_years_value_extracted(failures):
    if not WHITFIELD.exists():
        failures.append("Whitfield fixture not found -- skipping")
        return
    try:
        data = _run_with_years_cell("3 years")
    except Exception as e:
        failures.append(f"raised: {e}")
        return
    inputs = data.get("inputs", {})
    flags = data.get("flags", {})
    if inputs.get("years_income_to_leave_family") != 3:
        failures.append(f"expected years_income_to_leave_family=3 for '3 years', got: "
                         f"{inputs.get('years_income_to_leave_family')!r}")
    if flags.get("years_income_to_leave_family_defaulted"):
        failures.append("expected years_income_to_leave_family_defaulted=False for a clear '3 years' answer")


def test_genuinely_unclear_answer_still_defaults(failures):
    """Regression guard: the original Lange-incident default must still apply
    to an answer with no digits at all."""
    if not WHITFIELD.exists():
        failures.append("Whitfield fixture not found -- skipping")
        return
    try:
        data = _run_with_years_cell("no")
    except Exception as e:
        failures.append(f"raised: {e}")
        return
    inputs = data.get("inputs", {})
    flags = data.get("flags", {})
    if inputs.get("years_income_to_leave_family") != 1:
        failures.append(f"expected the 1-year SOP default for 'no', got: "
                         f"{inputs.get('years_income_to_leave_family')!r}")
    if not flags.get("years_income_to_leave_family_defaulted"):
        failures.append("expected years_income_to_leave_family_defaulted=True for 'no'")


def main():
    failures = []
    test_free_text_years_value_extracted(failures)
    test_genuinely_unclear_answer_still_defaults(failures)

    if failures:
        print("FAIL: years-income free-text acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: years-income free-text acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
