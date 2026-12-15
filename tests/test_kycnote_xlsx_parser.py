#!/usr/bin/env python3
"""
Regression test for kycnote/scripts/extract_fact_finder.py's extract_xlsx().

Feeds it a workbook written by plain, unmodified openpyxl — the same shape any
openpyxl-based tool (including this repo's own fixture generator) produces —
and asserts every cell round-trips. Guards two real defects found and fixed in
this parser (2026-09-01):

  1. openpyxl writes text cells as inline strings (<c t="inlineStr"><is><t>..
     </t></is></c>), not the shared-strings form (<c t="s"><v>INDEX</v></c>)
     that Excel itself writes. The parser previously only understood the
     latter, so every inline-string cell silently came back empty.
  2. openpyxl writes relationship Targets as package-absolute paths
     ("/xl/worksheets/sheet1.xml"). The parser naively did "xl/" + target,
     producing "xl//xl/worksheets/sheet1.xml" for an absolute target — matching
     nothing in the zip, so EVERY sheet came back empty, not just cells.

Run: python3 tests/test_kycnote_xlsx_parser.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "kycnote" / "scripts"))
from extract_fact_finder import extract_xlsx  # noqa: E402

from openpyxl import Workbook


def _build_plain_openpyxl_workbook(path):
    """A minimal workbook using openpyxl's untouched defaults — inline strings,
    package-absolute relationship Targets — no post-processing of any kind."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Fact Finder"
    ws.cell(row=1, column=1, value="text cell one")
    ws.cell(row=1, column=2, value="text cell two")
    ws.cell(row=2, column=1, value=12345)
    ws.cell(row=2, column=2, value="")

    ws2 = wb.create_sheet("Type Here")
    ws2.append(["", "Field", "Information"])
    ws2.append(["", "First Name", "Regression"])
    ws2.append(["", "Last Name", "Tester"])

    wb.save(path)


def main():
    failures = []
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "plain_openpyxl.xlsx"
        _build_plain_openpyxl_workbook(path)

        sheets = extract_xlsx(str(path))

        if set(sheets.keys()) != {"Fact Finder", "Type Here"}:
            failures.append(f"expected sheets ['Fact Finder', 'Type Here'], got {list(sheets.keys())}")

        ff_rows = sheets.get("Fact Finder", [])
        if len(ff_rows) < 2 or ff_rows[0][0] != "text cell one" or ff_rows[0][1] != "text cell two":
            failures.append(f"inline-string cells not read correctly: {ff_rows[:2]!r}")
        if len(ff_rows) < 2 or ff_rows[1][0] != "12345":
            failures.append(f"numeric cell not read correctly: {ff_rows[1] if len(ff_rows) > 1 else None!r}")

        th_rows = sheets.get("Type Here", [])
        found_first = any(len(r) > 2 and r[1] == "First Name" and r[2] == "Regression" for r in th_rows)
        found_last = any(len(r) > 2 and r[1] == "Last Name" and r[2] == "Tester" for r in th_rows)
        if not (found_first and found_last):
            failures.append(f"'Type Here' label/value rows not read correctly: {th_rows!r}")

    if failures:
        print("FAIL: kycnote xlsx parser regression test", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: kycnote xlsx parser reads a plain openpyxl-written workbook correctly "
          "(inline strings + package-absolute relationship paths)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
