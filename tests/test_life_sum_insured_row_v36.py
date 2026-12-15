#!/usr/bin/env python3
"""
Regression guard for the inscalc Life 'Sum Insured' ROW INDEX on the v3.6
Insurance Needs Calculator layout.

Background: the calculator template churned v3.1 -> v3.5 -> v3.6 within days.
- An intermediate v3.5 restructure inserted a Funeral/End-of-Life line, which
  shifted Life 'Sum Insured' up by one row for a while.
- PR #124 (closed) proposed repointing extract_results.py from 0-idx row 12 to
  row 11 to chase that intermediate layout.
- The FINAL v3.6 template (the one that shipped, PR #126) places Life
  'Sum Insured' back at 0-idx **row 12** (Excel row 13), with 'RECOMMENDED COVER'
  as a header at 0-idx row 11 and 'Basis' text at 0-idx row 13.

extract_results.py reads 0-idx row 12, which is correct for v3.6. If anyone
repoints it to row 11 (chasing the stale intermediate layout), it would read the
'RECOMMENDED COVER' header text, safe_num() would return 0.0, and **every
insurance-scoped client's Life recommendation would silently come back as $0**.

This test builds a minimal workbook that mimics the v3.6 cover-sheet layout with
literal cached values (so python-calamine / openpyxl read them directly, exactly
as they would from a LibreOffice-recalculated file) and asserts extract_results
reads the real Sum Insured figure, not the header row above it.

Run: python3 tests/test_life_sum_insured_row_v36.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))

from openpyxl import Workbook
import extract_results as er

LIFE_SUM_INSURED = 741000.0   # Aaron Hogan's real figure from PR #124's report
TPD_SUM_INSURED = 478000.0


def _build_v36_like_workbook(path):
    """A minimal, already-'recalculated' workbook in the v3.6 cover-sheet layout.

    Only the cells extract_results.py actually reads are populated; everything
    else is left blank (safe_num treats it as 0). Values are literals, not
    formulas, so they read back as cached values without LibreOffice.
    Excel rows are 1-indexed here; extract_results uses 0-indexed internally.
    """
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff["A1"] = "FACT FINDER — CLIENT INPUTS"   # A1 title so calamine keeps row 1
                                               # (it trims LEADING empty rows, which
                                               # would otherwise shift every index up).

    life = wb.create_sheet("Life Insurance")
    life["A1"] = "LIFE INSURANCE"              # keep row 1 -> stable 0-idx = Excel row - 1
    # Row 4 (Excel) = Strategy-A income replacement — the recalc sentinel (must be > 0).
    life["B4"] = 250000.0
    life["A12"] = "RECOMMENDED COVER"          # 0-idx row 11 — header text (the trap)
    life["A13"] = "Sum Insured"                # 0-idx row 12 — the real value row
    life["B13"] = LIFE_SUM_INSURED
    life["C13"] = LIFE_SUM_INSURED - 200000    # Strategy B
    life["A14"] = "Basis"                      # 0-idx row 13 — text ('DIME method')
    life["B14"] = "DIME method"

    tpd = wb.create_sheet("TPD Insurance")
    tpd["A1"] = "TPD INSURANCE"
    tpd["A12"] = "Sum Insured"                 # 0-idx row 11
    tpd["B12"] = TPD_SUM_INSURED
    tpd["C12"] = TPD_SUM_INSURED - 150000

    ip = wb.create_sheet("Income Protection")
    ip["A1"] = "INCOME PROTECTION"
    ip["B5"] = 20833.0                         # 0-idx row 4 — gross monthly (alt sentinel)
    ip["B18"] = 12000.0                        # 0-idx row 17 — recommended IP

    trauma = wb.create_sheet("Trauma Insurance")
    trauma["A1"] = "TRAUMA / CRITICAL ILLNESS"
    trauma["B12"] = "DEFERRED"                 # 0-idx row 11

    wb.save(path)


def test_life_sum_insured_is_read_from_row_12(failures):
    with tempfile.TemporaryDirectory() as tmp:
        xlsx = Path(tmp) / "v36_layout.xlsx"
        _build_v36_like_workbook(xlsx)
        result = er.extract_from_file(str(xlsx), inputs={})

        got = result["life"]["strategy_a_dime"]["cover_required"]
        if got != LIFE_SUM_INSURED:
            failures.append(
                f"Life Sum Insured read {got!r}, expected {LIFE_SUM_INSURED} "
                f"(0-idx row 12 / Excel row 13). A value of 0 means the reader is "
                f"pointing at the 'RECOMMENDED COVER' header row 11 again — the v3.6 "
                f"$0-Life regression PR #124 would have caused."
            )
        # And it must never silently pick up the header/basis text as $0.
        if got == 0:
            failures.append("Life cover_required is $0 — the row index is off (see PR #124).")

        tpd_got = result["tpd"]["strategy_a_needs"]["cover_required"]
        if tpd_got != TPD_SUM_INSURED:
            failures.append(
                f"TPD Sum Insured read {tpd_got!r}, expected {TPD_SUM_INSURED} "
                f"(0-idx row 11 / Excel row 12)."
            )


def main():
    failures = []
    test_life_sum_insured_is_read_from_row_12(failures)
    if failures:
        print("FAIL: inscalc Life/TPD sum-insured row-index guard (v3.6)", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: inscalc Life/TPD sum-insured row-index guard (v3.6)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
