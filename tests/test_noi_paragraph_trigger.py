#!/usr/bin/env python3
"""
Regression test (2026-10-26): the "notice of intent to claim a deduction"
reminder appeared in a real client's SOA although they had only salary sacrifice
($15,600) and $0 personal deductible / $0 non-concessional contributions.
DeleteIfPersonalDeductibleContributions was keyed on salary sacrifice (row 35)
and personal deductible contributions (row 36) by text presence, so any salary
sacrifice kept the paragraph, and non-concessional contributions (row 37) were
ignored.

The NOI applies only to personal (after-tax) contributions a client may claim
as a deduction, so the paragraph is now kept only when personal deductible
contributions (row 36) or non-concessional contributions (row 37) are above $0.

Run: python3 tests/test_noi_paragraph_trigger.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402

from openpyxl import Workbook

NOI_OPENING = "As you are currently making personal deductible contributions to your superannuation fund, you must"


def _build_ff(path, *, salary_sacrifice=None, pdc=None, ncc=None):
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=11, column=2, value="Test")
    ff.cell(row=13, column=2, value="Client")
    ff.cell(row=45, column=2, value="Single")
    for row, value in ((35, salary_sacrifice), (36, pdc), (37, ncc)):
        if value is not None:
            ff.cell(row=row, column=2, value=value)

    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])

    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])

    wb.save(path)


def _read(**kwargs):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, **kwargs)
        with open(path, "rb") as f:
            return soatool.read_fact_finder(f.read(), "Balanced", False)


CASES = [
    # (label, fact finder inputs, expect paragraph deleted)
    ("salary sacrifice only (real case)", dict(salary_sacrifice=15600, pdc=0, ncc=0), True),
    ("nothing recorded", dict(), True),
    ("'$0' text values", dict(salary_sacrifice="$15,600", pdc="$0", ncc="$0.00"), True),
    ("personal deductible contributions", dict(pdc=5000), False),
    ("non-concessional contributions only", dict(ncc=20000), False),
    ("'$5,000' text PDC", dict(pdc="$5,000"), False),
]


def test_conditional(failures):
    for label, inputs, expect_deleted in CASES:
        _, cond = _read(**inputs)
        got = cond.get("DeleteIfPersonalDeductibleContributions")
        if got is not expect_deleted:
            failures.append(f"{label}: DeleteIfPersonalDeductibleContributions={got!r}, expected {expect_deleted}")


def test_amounts_carried_for_wording(failures):
    data, _ = _read(ncc=20000)
    if data.get("_noi_pdc") != 0 or data.get("_noi_ncc") != 20000:
        failures.append(f"expected _noi_pdc=0 and _noi_ncc=20000, got {data.get('_noi_pdc')!r} / {data.get('_noi_ncc')!r}")


def test_template_wording_matches(failures):
    # process_soa rewrites the NOI opening for NCC-only clients; the template must still contain that exact text.
    from docx import Document
    doc = Document(str(REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"))
    if not any(NOI_OPENING in p.text for p in doc.paragraphs):
        failures.append("Master_SOA_Template.docx no longer contains the NOI opening sentence the wording step replaces")


def main():
    failures = []
    test_conditional(failures)
    test_amounts_carried_for_wording(failures)
    test_template_wording_matches(failures)

    if failures:
        print("FAIL: NOI paragraph trigger tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: NOI paragraph trigger tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
