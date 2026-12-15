#!/usr/bin/env python3
"""
Acceptance test for Workstream 6p (2026-09-06) — the ongoing-commission "0.0"
bug found while triaging 10 more real SOAs with an Uploads/ folder (following
Workstream 6o's batch of 5).

Root cause: the "On-Going Commission" table columns' placeholder cells read
e.g. "0.0 p.a. (22%)" — no leading "$" at all, unlike the "Upfront Commission"
columns' "$0.0 p.a. (66%)". fill_insurance_commissions() required a literal "$"
to consider a cell fillable ("if not mpct or '$' not in txt: continue"), so
every ongoing-commission figure silently stayed "0.0" forever, regardless of
the premium — confirmed on a real client whose premium and upfront commission
were both correctly resolved ($8,990.28 premium -> $5,933.58 upfront at 66%),
yet the ongoing column still showed a flat "0.0 p.a. (22%)". At least 8 of the
15 real SOAs checked across two triage rounds show this exact defect.

Fix: drop the "$"-required guard (the "(NN%)" match plus the upfront/ongoing
column classification from the header is already specific enough) and anchor
the replacement regex at the start of the cell so it adds a "$" whether or not
the placeholder had one. Same bug, same fix, in both newsoatool and legacy
soatool (soatool/soatool.py has the identical hardcoded-rates version).

Run: python3 tests/test_workstream6p.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent


def _build_commission_table(doc, ongoing_has_dollar):
    """Mirrors the real template's shape: a 6-column commission table with a
    66%/22% 'total' row and a 10%/90% licensee/Brightday split row. Set
    `ongoing_has_dollar=False` to reproduce the confirmed real-world template
    defect (no leading "$" on the On-Going Commission placeholder cells)."""
    tb = doc.add_table(rows=3, cols=6)
    hdr = tb.rows[0].cells
    hdr[0].text = "Insurer"
    hdr[1].text = "Initial Premium*"
    hdr[2].text = "Upfront Commission"
    hdr[3].text = "Upfront Commission"
    hdr[4].text = "On-Going Commission"
    hdr[5].text = "On-Going Commission"

    ongoing_placeholder = "$0.0 p.a. ({}%)" if ongoing_has_dollar else "0.0 p.a. ({}%)"

    row1 = tb.rows[1].cells
    row1[0].text = "OnePath OneCare"
    row1[1].text = "$8,990.28 p.a."
    row1[2].text = "$0.0 p.a. (66%)"
    row1[3].text = "$0.0 p.a. (66%)"
    row1[4].text = ongoing_placeholder.format(22)
    row1[5].text = ongoing_placeholder.format(22)

    row2 = tb.rows[2].cells
    row2[0].text = "OnePath OneCare"
    row2[1].text = "$8,990.28 p.a."
    row2[2].text = "$ p.a. (10%)"
    row2[3].text = "$ p.a. (90%)"
    row2[4].text = ongoing_placeholder.format(10)
    row2[5].text = ongoing_placeholder.format(90)
    return tb


def test_newsoatool_fills_ongoing_commission_without_dollar_sign(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    from docx import Document

    doc = Document()
    _build_commission_table(doc, ongoing_has_dollar=False)
    n = soatool.fill_insurance_commissions(doc)

    tb = doc.tables[0]
    ongoing_total_cell = tb.rows[1].cells[4].text  # 22% "total" cell
    ongoing_licensee_cell = tb.rows[2].cells[4].text  # 10% split
    ongoing_brightday_cell = tb.rows[2].cells[5].text  # 90% split

    if "0.0" in ongoing_total_cell or "$" not in ongoing_total_cell:
        failures.append(f"expected the ongoing-commission total cell to be filled "
                         f"with a real $ amount, still shows: {ongoing_total_cell!r}")
    # 8990.28 * 0.22 = 1977.86
    if "1,977.86" not in ongoing_total_cell:
        failures.append(f"expected $1,977.86 (22% of $8,990.28), got: {ongoing_total_cell!r}")
    if "197.79" not in ongoing_licensee_cell:
        failures.append(f"expected the 10% licensee split ($197.79), got: {ongoing_licensee_cell!r}")
    if "1,780.07" not in ongoing_brightday_cell and "1,780.08" not in ongoing_brightday_cell:
        failures.append(f"expected the 90% Brightday split (~$1,780.07), got: {ongoing_brightday_cell!r}")
    if n < 4:
        failures.append(f"expected at least 4 cells filled, function reported {n}")


def test_newsoatool_still_fills_when_dollar_sign_present(failures):
    """Regression guard: the pre-existing (correct) upfront behaviour, and an
    ongoing column that DOES have a '$' in its placeholder, must still work."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    from docx import Document

    doc = Document()
    _build_commission_table(doc, ongoing_has_dollar=True)
    soatool.fill_insurance_commissions(doc)

    tb = doc.tables[0]
    upfront_total_cell = tb.rows[1].cells[2].text
    ongoing_total_cell = tb.rows[1].cells[4].text
    if "5,933.58" not in upfront_total_cell:
        failures.append(f"expected the upfront total ($5,933.58) still correct, got: {upfront_total_cell!r}")
    if "1,977.86" not in ongoing_total_cell:
        failures.append(f"expected the ongoing total correct even with a pre-existing "
                         f"'$', got: {ongoing_total_cell!r}")


def test_legacy_soatool_has_the_same_fix(failures):
    sys.path.insert(0, str(REPO_ROOT / "soatool"))
    import soatool
    from docx import Document

    doc = Document()
    _build_commission_table(doc, ongoing_has_dollar=False)
    soatool.fill_insurance_commissions(doc)

    tb = doc.tables[0]
    ongoing_total_cell = tb.rows[1].cells[4].text
    if "1,977.86" not in ongoing_total_cell:
        failures.append(f"legacy soatool: expected the ongoing total filled "
                         f"($1,977.86), got: {ongoing_total_cell!r}")


def main():
    failures = []
    test_newsoatool_fills_ongoing_commission_without_dollar_sign(failures)
    test_newsoatool_still_fills_when_dollar_sign_present(failures)
    test_legacy_soatool_has_the_same_fix(failures)

    if failures:
        print("FAIL: Workstream 6p acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6p acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
