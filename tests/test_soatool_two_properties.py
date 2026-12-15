#!/usr/bin/env python3
"""
newsoatool: every investment property is in the assets/liabilities rows (2026-11-16).

The Fact Finder lists one investment property per column (rows 76 value / 77 debt). The
totals added every column, but the "Investment property" rows showed only the first, so a
second property was in Total Assets / Total Liabilities with no row and the tables did not
add up. Adds a second property to the synthetic Whitfield Fact Finder via ff_overrides.

Run: python3 tests/test_soatool_two_properties.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
import soatool  # noqa: E402

FF = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "Fact_Finder_Whitfield.xlsx"


def _money(s):
    return float(str(s or "0").replace("$", "").replace(",", "") or 0)


def main():
    failures = []
    read = lambda ovr: soatool.read_fact_finder(FF.read_bytes(), "High Growth", True, platform="Pearl X",
                                                ff_overrides=ovr)[0]
    base = read({(76, 2): 600000, (77, 2): 250000})
    two = read({(76, 2): 600000, (77, 2): 250000, (76, 4): 1000000, (77, 4): 500000})
    if _money(two["{{ValueOfInvestmentProperty}}"]) != 1600000:
        failures.append(f"value row {two['{{ValueOfInvestmentProperty}}']!r}, expected $1,600,000")
    if _money(two["{{DebtOnInvestmentProperty}}"]) != 750000:
        failures.append(f"debt row {two['{{DebtOnInvestmentProperty}}']!r}, expected $750,000")
    if _money(base["{{ValueOfInvestmentProperty}}"]) != 600000:
        failures.append("a single property should show just its own value")
    # The rows must move with the totals: the second property adds the same amount to both.
    for row, tot in (("{{ValueOfInvestmentProperty}}", "{{TotalAssetValue}}"),
                     ("{{DebtOnInvestmentProperty}}", "{{TotalLiabilityValue}}")):
        if tot not in two:
            failures.append(f"{tot} missing from the data map")
        else:
            if _money(two[tot]) - _money(base[tot]) != _money(two[row]) - _money(base[row]):
                failures.append(f"{row} and {tot} moved by different amounts")
    for f in failures:
        print("FAIL", f, file=sys.stderr)
    print("PASS: newsoatool every investment property shown" if not failures else f"{len(failures)} failure(s)")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
