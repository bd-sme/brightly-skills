#!/usr/bin/env python3
"""
Regression test (Workstream 4a addendum, 2026-09-01): newsoatool's dependant-age
reader previously looked ONLY at the numeric "Fact Finder" sheet's row 56. A real
Fact Finder using the "Type Here" wide-row convention exclusively (or where the two
sheets disagree) silently came back with the WRONG dependant count — the root cause
of an incorrect "3 dependents" figure on a real client. read_fact_finder() now checks
both sources, falls back correctly when one is empty, and flags when they actively
disagree.

Builds two minimal synthetic Fact Finders directly (not via the Whitfield fixture,
which deliberately keeps both sources in agreement) to exercise both cases:
  1. Numeric sheet empty, Type Here has ages -> read_fact_finder falls back correctly,
     no disagreement flagged (nothing to disagree about).
  2. Numeric sheet and Type Here sheet have DIFFERENT ages -> disagreement is flagged.

Run: python3 tests/test_dependant_age_dual_source.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402

from openpyxl import Workbook


def _build_ff(path, *, numeric_age=None, type_here_age=None):
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=11, column=2, value="Test")   # first name — numeric-sheet path is used
    ff.cell(row=13, column=2, value="Client")
    ff.cell(row=45, column=2, value="Single")
    if numeric_age is not None:
        ff.cell(row=56, column=2, value=numeric_age)

    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])
    if type_here_age is not None:
        th.append(["", "Why are they dependent on you?", "Full-time student"])
        th.append(["", "What are the ages of your dependents?", type_here_age])

    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])

    wb.save(path)


def test_fallback_when_numeric_empty(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, numeric_age=None, type_here_age=9)
        with open(path, "rb") as f:
            data, _cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        if data.get("_dependant_ages_numeric_sheet"):
            failures.append(f"expected empty numeric-sheet ages, got {data.get('_dependant_ages_numeric_sheet')!r}")
        th_ages = [a.rstrip("0").rstrip(".") if "." in a else a
                   for a in (data.get("_dependant_ages_type_here_sheet") or [])]
        if th_ages != ["9"]:
            failures.append(f"expected Type Here ages ['9'], got {data.get('_dependant_ages_type_here_sheet')!r}")
        if data.get("{{NoDependants}}") != "1":
            failures.append(f"expected NoDependants='1' (fallback to Type Here), got {data.get('{{NoDependants}}')!r}")
        if data.get("_dependant_age_sources_disagree"):
            failures.append("did not expect a disagreement flag when only one source has data")


def test_disagreement_flagged(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, numeric_age=9, type_here_age=14)
        with open(path, "rb") as f:
            data, _cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        if not data.get("_dependant_age_sources_disagree"):
            failures.append("expected a disagreement flag when numeric=9 and Type Here=14")


def main():
    failures = []
    test_fallback_when_numeric_empty(failures)
    test_disagreement_flagged(failures)
    if failures:
        print("FAIL: dependant age dual-source test", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: dependant age dual-source reader (numeric + Type Here, with disagreement flag)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
