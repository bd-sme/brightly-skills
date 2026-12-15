#!/usr/bin/env python3
"""
Regression guard: IP waiting period from accrued sick leave.

Sick leave is accrued in WORKING days (5 per week); insurer waiting periods are
CALENDAR days. 40 sick days = 8 weeks = 56 calendar days, and the recommended
wait is the NEAREST standard option (tie -> shorter), so 40 sick days -> 60 days.

Before 2026-11-05:
- the calculator sheet showed 'Effective Waiting Period: 40 days' (MAX(B7,30) —
  no weekends, not a real policy option), and
- extract_results snapped 56 calendar days DOWN to 30 days.

Also guards the double-conversion trap: populate_inscalc.py now writes the
already-snapped '60 days' into 'Income Protection'!B12, so extract_results must
derive the wait from B11 (raw sick days). Reading B12 and converting x7/5 again
would turn 60 into 84 -> '90 days'.

Run: python3 tests/test_ip_waiting_period_from_sick_leave_weeks.py
"""
import re
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))

from openpyxl import Workbook
import extract_results as er
import populate_inscalc as pi

# sick (working) days -> expected wait
CASES = {
    0: "30 days",     # no sick leave -> 30-day floor
    10: "30 days",    # 2 wks = 14 cal
    32: "30 days",    # 44.8 cal — still nearer 30
    33: "60 days",    # 46.2 cal — now nearer 60
    40: "60 days",    # Charlotte's case: 8 wks = 56 cal
    50: "60 days",    # 70 cal
    54: "90 days",    # 75.6 cal
    64: "90 days",    # 89.6 cal
    100: "6 months",  # 140 cal
    130: "6 months",  # 182 cal
    200: "1 year",    # 280 cal
}


def test_snap_nearest(failures):
    for days, want in CASES.items():
        got = er.snap_waiting_period(days, business_days=True)
        if got != want:
            failures.append(f"{days} sick days -> {got!r}, expected {want!r}")
    # A tie goes to the shorter wait (45 cal is equidistant from 30 and 60).
    if er.snap_waiting_period("45 days") != "30 days":
        failures.append("45 calendar days (tie) should resolve to the shorter '30 days'")
    # Fallback path (no live sheet) passes weeks x 7 as calendar days.
    if er.snap_waiting_period(f"{8 * 7:.0f} days") != "60 days":
        failures.append("8 weeks via the direct-calc fallback should be '60 days'")
    basis = er.describe_sick_leave_wait(40)
    if basis != "40 sick days = 8 weeks = 56 calendar days → nearest standard waiting period: 60 days":
        failures.append(f"unexpected waiting-period working text: {basis!r}")


def _excel_formula_wait(formula, sick_days):
    """Evaluate populate_inscalc's nested-IF formula for a given B7, so the
    sheet's displayed wait can't drift from the Python rule."""
    cal = sick_days * 7 / 5
    for limit, label in re.findall(r'<=([\d.]+),"([^"]+)"', formula):
        if cal <= float(limit):
            return label
    return re.findall(r'"([^"]+)"\)+$', formula)[0]


def test_sheet_formula_matches_python(failures):
    f = pi.SICK_LEAVE_WAIT_FORMULA
    for days in range(0, 600):
        sheet, py = _excel_formula_wait(f, days), er.snap_waiting_period(days, business_days=True)
        if sheet != py:
            failures.append(f"{days} sick days: sheet formula says {sheet!r}, extract_results says {py!r}")
            break


def test_extract_reads_raw_sick_days_not_snapped_cell(failures):
    with tempfile.TemporaryDirectory() as tmp:
        xlsx = Path(tmp) / "v36_ip.xlsx"
        wb = Workbook()
        ff = wb.active
        ff.title = "Fact Finder"
        ff["A1"] = "FACT FINDER — CLIENT INPUTS"
        life = wb.create_sheet("Life Insurance")
        life["A1"] = "LIFE INSURANCE"
        life["B4"] = 250000.0                 # recalc sentinel
        ip = wb.create_sheet("Income Protection")
        ip["A1"] = "INCOME PROTECTION"
        ip["B5"] = 10000.0
        ip["A11"], ip["B11"] = "Sick Leave Available (days)", 40
        ip["A12"], ip["B12"] = "Effective Waiting Period", "60 days"   # as recalculated
        ip["B18"] = 7000.0
        wb.create_sheet("TPD Insurance")["A1"] = "TPD INSURANCE"
        wb.create_sheet("Trauma Insurance")["A1"] = "TRAUMA"
        wb.save(xlsx)

        res = er.extract_from_file(str(xlsx), inputs={})
        got = res["ip"]["suggested_waiting_period"]
        if got != "60 days":
            failures.append(f"extract_results gave {got!r} for 40 sick days, expected '60 days' "
                            f"('90 days' = B12 was converted a second time)")


def main():
    failures = []
    test_snap_nearest(failures)
    test_sheet_formula_matches_python(failures)
    test_extract_reads_raw_sick_days_not_snapped_cell(failures)
    if failures:
        print("FAIL: IP waiting period from sick leave (weeks -> nearest option)", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: IP waiting period from sick leave (weeks -> nearest option)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
