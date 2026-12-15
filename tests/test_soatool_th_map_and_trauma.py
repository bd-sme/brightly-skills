#!/usr/bin/env python3
"""
newsoatool: two Fact Finder mapping fixes (2026-11-19), found while mapping the Fact Find 4.x template.

1. Type Here fallback rows 97-99. The template's Fact Finder sheet has ='Type Here'!C59 (receiving
   contributions) on row 97, C61 (5-year return) on row 98 and C62 (adviser fee) on row 99. The
   fallback map had 97 <- 5-year return and 99 <- receiving contributions, so a Type Here-only file
   put the 5-year return into the fund's "receiving contributions". Fund type (row 91 <- C54) was not
   mapped at all.
2. Current trauma cover. {{CurrentUnderwrittenTraumaInsurance}} was filled from the TPD row (103), so
   the SOA showed the TPD figure as trauma. The Fact Find only records trauma outside super as Yes/No
   (row 137): Yes -> "Not confirmed", No -> "Nil".

Run: python3 tests/test_soatool_th_map_and_trauma.py
"""
import io
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
import soatool  # noqa: E402

FF = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "Fact_Finder_Whitfield.xlsx"


def _type_here_only_workbook():
    """A Fact Find whose Fact Finder sheet is blank (forcing the Type Here fallback). Type Here rows are
    1-indexed sheet rows; answers in column C (fund 1) and D (fund 2)."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.title = "Fact Finder"
    th = wb.create_sheet("Type Here")
    answers = {9: "Test", 11: "Client", 54: "Accumulation", 55: "Example Super", 56: 250000,
               59: "Yes", 60: "Balanced", 61: "7.5%", 62: "1.1% capped", 64: "No"}
    for row, v in answers.items():
        th.cell(row=row, column=3, value=v)
    th.cell(row=55, column=4, value="Second Super")       # fund 2 name
    th.cell(row=56, column=4, value=50000)
    th.cell(row=54, column=4, value="Defined Benefit")
    th.cell(row=59, column=4, value="No")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_type_here_fund_rows(failures):
    data, _ = soatool.read_fact_finder(_type_here_only_workbook(), "High Growth", True, platform="Pearl X")
    funds = data.get("_funds_data") or []
    if len(funds) != 2:
        failures.append(f"expected 2 funds from Type Here, got {len(funds)}: {funds!r}")
        return
    f1, f2 = funds
    if f1["receiving_contributions"] != "yes":
        failures.append(f"fund 1 receiving_contributions {f1['receiving_contributions']!r}, expected 'yes' "
                        f"(the 5-year return used to land here)")
    if f2["receiving_contributions"] != "no":
        failures.append(f"fund 2 receiving_contributions {f2['receiving_contributions']!r}, expected 'no'")
    if f1["type"] != "Accumulation" or f2["type"] != "Defined Benefit":
        failures.append(f"fund types {f1['type']!r} / {f2['type']!r}, expected Accumulation / Defined Benefit")


def _read(ovr):
    data, _ = soatool.read_fact_finder(FF.read_bytes(), "High Growth", False, platform="Pearl X", ff_overrides=ovr)
    return data


def test_trauma_not_from_tpd(failures):
    uw = {(100, 2): "Yes", (102, 2): 600000, (103, 2): 500000, (108, 2): "Medically Underwritten"}
    for answer, want in (("Yes", "Not confirmed"), ("No", "Nil"), ("", "Not confirmed")):
        d = _read({**uw, (137, 2): answer})
        got = d.get("{{CurrentUnderwrittenTraumaInsurance}}")
        if got != want:
            failures.append(f"trauma outside super {answer!r}: got {got!r}, expected {want!r}")
        if "500,000" in str(got):
            failures.append("trauma still shows the TPD sum insured")
    tpd = _read(uw).get("{{CurrentUnderwrittenTPDInsurance}}")
    if "500,000" not in str(tpd):
        failures.append(f"TPD should be unchanged ($500,000), got {tpd!r}")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            fails += [f"{name}: {m}" for m in f]
    for m in fails:
        print("FAIL", m, file=sys.stderr)
    print("PASS: newsoatool Type Here fund rows + trauma" if not fails else f"{len(fails)} failure(s)")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
