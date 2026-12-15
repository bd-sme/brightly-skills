#!/usr/bin/env python3
"""
Regression test (2026-09-23): found on a real client's SOA, flagged by an
earlier AI-review pass 13 days before anyone fixed it. The "Based on the
information you have provided" summary block unconditionally stated "You own
your primary residence valued at approximately {{ValueOfPrimaryResidence}}
with a mortgage of approximately {{DebtOnPrimaryResidence}}." with NO
conditional gating it at all -- for a client who rents and has never owned a
home, this rendered as "You own your primary residence valued at approximately
 with a mortgage of approximately ." (both merge fields blank), a flatly false
and grammatically broken statement in a real advice document.

Fixed by adding DeleteIfNoPrimaryResidence / DeleteIfOwnsPrimaryResidence
conditionals (keyed on the same {{ValueOfPrimaryResidence}} signal already
used for the REVIEW_CONTEXT summary) and wrapping the sentence, plus a
"You currently rent your home." alternative for renters, in both
newsoatool/ and soatool/'s copies of Master_SOA_Template.docx.

Run: python3 tests/test_primary_residence_conditional.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402

from openpyxl import Workbook


def _build_ff(path, *, primary_residence_value):
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=11, column=2, value="Test")
    ff.cell(row=13, column=2, value="Client")
    ff.cell(row=45, column=2, value="Single")
    if primary_residence_value is not None:
        ff.cell(row=73, column=2, value=primary_residence_value)

    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])

    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])

    wb.save(path)


def test_renter_deletes_ownership_sentence(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, primary_residence_value=None)
        with open(path, "rb") as f:
            data, cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        if not cond.get("DeleteIfNoPrimaryResidence"):
            failures.append("expected DeleteIfNoPrimaryResidence=True for a client with no "
                             "recorded primary residence value (i.e. a renter)")
        if cond.get("DeleteIfOwnsPrimaryResidence"):
            failures.append("expected DeleteIfOwnsPrimaryResidence=False for a renter")


def test_homeowner_keeps_ownership_sentence(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, primary_residence_value=850000)
        with open(path, "rb") as f:
            data, cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        if cond.get("DeleteIfNoPrimaryResidence"):
            failures.append("expected DeleteIfNoPrimaryResidence=False for a client with a "
                             "recorded primary residence value")
        if not cond.get("DeleteIfOwnsPrimaryResidence"):
            failures.append("expected DeleteIfOwnsPrimaryResidence=True for a homeowner")


def test_template_has_the_conditional_and_renter_line(failures):
    from docx import Document
    for rel in ("newsoatool/Master_SOA_Template.docx", "soatool/Master_SOA_Template.docx"):
        doc = Document(str(REPO_ROOT / rel))
        texts = [p.text for p in doc.paragraphs]
        if "{{DeleteIfNoPrimaryResidence}}" not in texts:
            failures.append(f"{rel}: missing {{{{DeleteIfNoPrimaryResidence}}}} marker")
        if "{{EndDeleteIfNoPrimaryResidence}}" not in texts:
            failures.append(f"{rel}: missing {{{{EndDeleteIfNoPrimaryResidence}}}} marker")
        if "You currently rent your home." not in texts:
            failures.append(f"{rel}: missing the renter alternative sentence")


def main():
    failures = []
    test_renter_deletes_ownership_sentence(failures)
    test_homeowner_keeps_ownership_sentence(failures)
    test_template_has_the_conditional_and_renter_line(failures)

    if failures:
        print("FAIL: primary-residence conditional acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: primary-residence conditional acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
