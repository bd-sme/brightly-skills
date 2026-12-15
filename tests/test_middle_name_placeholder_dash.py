#!/usr/bin/env python3
"""
Regression test (2026-09-16): found on Abhana Tiwari's SOA. Her Fact Finder's
"Middle Name(s)" field is a literal "-" -- the Fact Finder's own convention for
"none supplied" on an optional field. read_fact_finder() built her full name by
joining first/middle/last name whenever the middle-name cell was non-empty, so
the placeholder dash was included literally: "Abhana - Tiwari" instead of
"Abhana Tiwari". This appeared throughout both the SOA and OFA (title page,
signature blocks, applicant/trustee tables, OFA address block).

Fixed by treating a middle-name cell consisting only of dashes/periods (and
whitespace) as blank before joining the full name.

Run: python3 tests/test_middle_name_placeholder_dash.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402

from openpyxl import Workbook


def _build_ff(path, *, middle_name):
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=10, column=2, value="Mrs")
    ff.cell(row=11, column=2, value="Abhana")
    ff.cell(row=12, column=2, value=middle_name)
    ff.cell(row=13, column=2, value="Tiwari")
    ff.cell(row=15, column=2, value="23/02/1986")
    ff.cell(row=45, column=2, value="Married")

    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])

    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])

    wb.save(path)


def test_dash_placeholder_middle_name_excluded(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, middle_name="-")
        with open(path, "rb") as f:
            data, _cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        full_name = data.get("{{ClientFullName}}", "")
        if " - " in full_name or full_name.strip().startswith("-") or full_name.strip().endswith("-"):
            failures.append(f"placeholder dash leaked into full name: {full_name!r}")
        if full_name != "Abhana Tiwari":
            failures.append(f"expected 'Abhana Tiwari', got {full_name!r}")


def test_genuine_middle_name_still_included(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, middle_name="Kaur")
        with open(path, "rb") as f:
            data, _cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        full_name = data.get("{{ClientFullName}}", "")
        if full_name != "Abhana Kaur Tiwari":
            failures.append(f"expected a genuine middle name to still be included, got {full_name!r}")


def test_blank_middle_name_still_works(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, middle_name="")
        with open(path, "rb") as f:
            data, _cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        full_name = data.get("{{ClientFullName}}", "")
        if full_name != "Abhana Tiwari":
            failures.append(f"expected 'Abhana Tiwari' for a genuinely blank middle name, got {full_name!r}")


def main():
    failures = []
    test_dash_placeholder_middle_name_excluded(failures)
    test_genuine_middle_name_still_included(failures)
    test_blank_middle_name_still_works(failures)

    if failures:
        print("FAIL: middle-name placeholder-dash acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: middle-name placeholder-dash acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
