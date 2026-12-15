#!/usr/bin/env python3
"""
Regression test (2026-09-16): found on Abhana Tiwari's SOA. She declined an
insurance review entirely (scenario 5 — "No insurance, doesn't want insurance",
no_insurance=True), yet her Advice Limitations section rendered a "Personal
Insurance (Trauma)" paragraph reading "Whilst you have agreed to undergo an
insurance review to take out underwritten Life, TPD and Income Protection
cover, Trauma insurance was not discussed…" — false: she never agreed to any
insurance review, let alone one covering Life/TPD/IP with only Trauma excluded.

Root cause: "DeleteIfScopedTrauma" (and its TPD counterpart) were keyed only
on `no_trauma_flag`/`no_tpd_flag`, not on whether insurance was scoped in at
all. This paragraph's wording only makes sense for a client who genuinely has
Life/TPD/IP advice in this SOA with trauma specifically excluded (e.g. Graham
Milne, David Iacobucci) — not a client with no insurance advice whatsoever.
Fixed by also suppressing it whenever the insurance scenario is 5 or 6 (no
insurance scoped in at all), matching the existing "DeleteIfNoScopedInsurance"
signal used elsewhere for the same distinction.

Run: python3 tests/test_no_scoped_trauma_tpd_limitation_wording.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402


def _conditionals(*, no_trauma, no_tpd, scenario):
    xlsx_bytes = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
    # read_fact_finder needs real xlsx bytes for the Fact Finder; build a minimal one.
    import tempfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        wb = Workbook()
        ff = wb.active
        ff.title = "Fact Finder"
        ff.cell(row=11, column=2, value="Test")
        ff.cell(row=13, column=2, value="Client")
        ff.cell(row=45, column=2, value="Single")
        wb.create_sheet("Type Here").append(["", "Field", "Information"])
        wb.create_sheet("Insurance Inputs").append(["Field", "Value"])
        wb.save(path)
        with open(path, "rb") as f:
            _data, conditionals = soatool.read_fact_finder(
                f.read(), "Balanced", no_trauma_flag=no_trauma, no_tpd_flag=no_tpd,
                no_insurance_flag=(scenario in {"5", "6"}), scenario=scenario)
    return conditionals


def test_no_insurance_at_all_suppresses_trauma_limitation(failures):
    # "DeleteIfScopedTrauma" True means the paragraph IS deleted/suppressed.
    cond = _conditionals(no_trauma=True, no_tpd=True, scenario="5")
    if not cond.get("DeleteIfScopedTrauma"):
        failures.append("expected the 'agreed to take out Life/TPD/IP, trauma excluded' "
                         "paragraph to be suppressed when no insurance was scoped in at all")
    if not cond.get("DeleteIfScopedTPD"):
        failures.append("expected the equivalent TPD-specific paragraph to be suppressed too")


def test_trauma_excluded_from_a_genuine_insurance_engagement_still_shows(failures):
    # e.g. Graham Milne / David Iacobucci: Life/TPD/IP genuinely in scope, trauma excluded.
    # "DeleteIfScopedTrauma" True means DELETE the "trauma wasn't discussed" limitation
    # paragraph (because trauma IS advised) — it should stay False here, i.e. NOT deleted,
    # so the limitation paragraph still renders.
    cond = _conditionals(no_trauma=True, no_tpd=False, scenario="1")
    if cond.get("DeleteIfScopedTrauma"):
        failures.append("expected the trauma-excluded-from-a-real-engagement paragraph to "
                         "still render (not be deleted) when insurance genuinely is in scope")


def main():
    failures = []
    test_no_insurance_at_all_suppresses_trauma_limitation(failures)
    test_trauma_excluded_from_a_genuine_insurance_engagement_still_shows(failures)

    if failures:
        print("FAIL: no-scoped-trauma/TPD limitation wording acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: no-scoped-trauma/TPD limitation wording acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
