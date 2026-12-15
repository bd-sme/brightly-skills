#!/usr/bin/env python3
"""
Regression test (2026-09-23, Trevor Simkin) for a sick-leave hours->weeks
conversion bug in extract_ff_inputs.py. The Insurance Inputs sheet may store
sick leave as a labelled string like "20 hours" or "92.5 hours". The old
parse_sick_leave() discarded the unit label entirely and guessed units purely
from magnitude (raw > 52 => must be hours, since a year has 52 weeks).
"92.5 hours" happened to exceed 52 so it converted correctly, but "20 hours"
did not, so it was silently taken as 20 WEEKS (5 months) of sick leave instead
of the true ~0.53 weeks -- a real error large enough to materially change an
Income Protection waiting-period recommendation.

Fixed by reading the units word itself ("hour"/"week") from the raw cell
first, and only falling back to the magnitude guess when no unit is present.

Run: python3 tests/test_sick_leave_hours_unit_parse.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))
from extract_ff_inputs import parse_sick_leave  # noqa: E402


def test_small_hours_value_converts(failures):
    """The bug case: a small hours figure that doesn't exceed the 52 magnitude
    threshold must still convert via the explicit unit label."""
    num, unit = parse_sick_leave("20 hours")
    if (num, unit) != (20.0, "hours"):
        failures.append(f"expected (20.0, 'hours') for '20 hours', got: {(num, unit)!r}")


def test_large_hours_value_still_converts(failures):
    """Regression guard: the original working case must still work."""
    num, unit = parse_sick_leave("92.5 hours")
    if (num, unit) != (92.5, "hours"):
        failures.append(f"expected (92.5, 'hours') for '92.5 hours', got: {(num, unit)!r}")


def test_explicit_weeks_label_not_misread_as_hours(failures):
    num, unit = parse_sick_leave("6 weeks")
    if (num, unit) != (6.0, "weeks"):
        failures.append(f"expected (6.0, 'weeks') for '6 weeks', got: {(num, unit)!r}")


def test_days_value_recognised(failures):
    """2026-09-28, Aniket Khairatkar: '6 days' has no 'hour'/'week' unit word at
    all, so it used to fall through to the magnitude guess (6 <= 52 => treated
    as 6 WEEKS) instead of being recognised as ~1.2 weeks."""
    num, unit = parse_sick_leave("6 days")
    if (num, unit) != (6.0, "days"):
        failures.append(f"expected (6.0, 'days') for '6 days', got: {(num, unit)!r}")


def test_bare_unlabelled_number_has_no_unit(failures):
    """No unit word present at all -- caller falls back to the magnitude guess."""
    num, unit = parse_sick_leave(4)
    if (num, unit) != (4.0, None):
        failures.append(f"expected (4.0, None) for a bare number, got: {(num, unit)!r}")


def test_end_to_end_weeks_sick_leave_value(failures):
    """Full extract_ff_inputs.py output: '20 hours' must land at ~0.53 weeks,
    not 20.0 weeks, with sick_leave_converted_from_hours=True."""
    import subprocess
    import json
    import re
    import shutil
    import tempfile
    import openpyxl

    WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
    fixture = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    if not fixture.exists():
        failures.append("Whitfield fixture not found -- skipping end-to-end test")
        return

    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "whitfield.xlsx"
        shutil.copy(fixture, work)
        wb = openpyxl.load_workbook(work)
        ws = wb["Insurance Inputs"]
        ws.cell(row=22, column=2, value="20 hours")  # row 21 (0-idx) -> openpyxl row 22
        wb.save(work)

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
             str(work), "sick_leave_unit_test"],
            capture_output=True, text=True, encoding="utf-8",
        )
        m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not m:
            failures.append(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:800]!r}\n"
                             f"stderr: {proc.stderr[:800]!r}")
            return
        data = json.loads(m.group())

    weeks = data["inputs"]["weeks_sick_leave"]
    converted = data["flags"]["sick_leave_converted_from_hours"]
    if not converted:
        failures.append("expected sick_leave_converted_from_hours=True for '20 hours'")
    if not (0.4 < weeks < 0.7):
        failures.append(f"expected weeks_sick_leave near 0.53 (20 hours / 38) for '20 hours', got: {weeks!r}")


def test_end_to_end_days_sick_leave_value(failures):
    """Full extract_ff_inputs.py output: '6 days' must land at ~1.2 weeks,
    not 6.0 weeks, with sick_leave_converted_from_days=True."""
    import subprocess
    import json
    import re
    import shutil
    import tempfile
    import openpyxl

    WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
    fixture = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    if not fixture.exists():
        failures.append("Whitfield fixture not found -- skipping end-to-end test")
        return

    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "whitfield.xlsx"
        shutil.copy(fixture, work)
        wb = openpyxl.load_workbook(work)
        ws = wb["Insurance Inputs"]
        ws.cell(row=22, column=2, value="6 days")  # row 21 (0-idx) -> openpyxl row 22
        wb.save(work)

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
             str(work), "sick_leave_days_unit_test"],
            capture_output=True, text=True, encoding="utf-8",
        )
        m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not m:
            failures.append(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:800]!r}\n"
                             f"stderr: {proc.stderr[:800]!r}")
            return
        data = json.loads(m.group())

    weeks = data["inputs"]["weeks_sick_leave"]
    converted = data["flags"]["sick_leave_converted_from_days"]
    if not converted:
        failures.append("expected sick_leave_converted_from_days=True for '6 days'")
    if not (1.0 < weeks < 1.4):
        failures.append(f"expected weeks_sick_leave near 1.2 (6 days / 5) for '6 days', got: {weeks!r}")


def test_months_value_recognised(failures):
    """2026-09-29, Trang Le: '3 months' has no 'hour'/'day'/'week' unit word at
    all, so it used to fall through to the magnitude guess (3 <= 52 => treated
    as 3 WEEKS) instead of being recognised as ~13 weeks."""
    num, unit = parse_sick_leave("3 months")
    if (num, unit) != (3.0, "months"):
        failures.append(f"expected (3.0, 'months') for '3 months', got: {(num, unit)!r}")


def test_end_to_end_months_sick_leave_value(failures):
    """Full extract_ff_inputs.py output: '3 months' must land at ~13 weeks,
    not 3.0 weeks, with sick_leave_converted_from_months=True."""
    import subprocess
    import json
    import re
    import shutil
    import tempfile
    import openpyxl

    WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
    fixture = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    if not fixture.exists():
        failures.append("Whitfield fixture not found -- skipping end-to-end test")
        return

    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "whitfield.xlsx"
        shutil.copy(fixture, work)
        wb = openpyxl.load_workbook(work)
        ws = wb["Insurance Inputs"]
        ws.cell(row=22, column=2, value="3 months")  # row 21 (0-idx) -> openpyxl row 22
        wb.save(work)

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
             str(work), "sick_leave_months_unit_test"],
            capture_output=True, text=True, encoding="utf-8",
        )
        m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not m:
            failures.append(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:800]!r}\n"
                             f"stderr: {proc.stderr[:800]!r}")
            return
        data = json.loads(m.group())

    weeks = data["inputs"]["weeks_sick_leave"]
    converted = data["flags"]["sick_leave_converted_from_months"]
    if not converted:
        failures.append("expected sick_leave_converted_from_months=True for '3 months'")
    if not (12.5 < weeks < 13.5):
        failures.append(f"expected weeks_sick_leave near 13.0 (3 months x 52/12) for '3 months', got: {weeks!r}")


def main():
    failures = []
    test_small_hours_value_converts(failures)
    test_large_hours_value_still_converts(failures)
    test_explicit_weeks_label_not_misread_as_hours(failures)
    test_days_value_recognised(failures)
    test_months_value_recognised(failures)
    test_bare_unlabelled_number_has_no_unit(failures)
    test_end_to_end_weeks_sick_leave_value(failures)
    test_end_to_end_days_sick_leave_value(failures)
    test_end_to_end_months_sick_leave_value(failures)

    if failures:
        print("FAIL: sick-leave hours-unit-parse acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: sick-leave hours-unit-parse acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
