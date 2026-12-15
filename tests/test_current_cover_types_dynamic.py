#!/usr/bin/env python3
"""
Regression test (2026-09-22): found on a real client's SOA. Whenever a client
currently holds underwritten insurance, several scenario_library.docx
paragraphs hardcoded "including Life, TPD and Income Protection cover" (or
"...Life, TPD, Income Protection and Trauma cover") regardless of which cover
types the client actually has. Already found wrong once this session on a
client falsely claimed to hold TPD they'd never had; found wrong again on a
client who has only ever held Life and TPD -- the template falsely claimed
she also holds Income Protection and Trauma.

Root cause of a second, related bug found on the same client: her existing
cover is a genuinely standalone EXTERNAL policy with no fund-column entry in
the Fact Finder at all (unlike the insurer-as-fund-column shape seen on other
real clients) -- so `has_underwritten` (fund-column-only detection) read
False even though rows 134/135 ("Do you have any existing life/TPD insurance
outside superannuation?") both say Yes. This left {{CurrentInsurer}}
unresolved and the SOA's insurance-summary sentence wrongly implying no
current cover.

Fixed by: (1) extending has_underwritten to also check the standalone-external
Q&A rows (134-137), and (2) deriving {{CurrentCoverTypesList}} dynamically from
whichever cover types are actually held (external Q&A rows, reclassified
standalone-insurer fund-column entries, or genuine fund-linked insurance) and
replacing every hardcoded cover-type list in scenario_library.docx with it.

Run: python3 tests/test_current_cover_types_dynamic.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402

from openpyxl import Workbook


def _build_ff(path, *, ext_life="No", ext_tpd="No", ext_ip="No", ext_trauma="No"):
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=11, column=2, value="Test")
    ff.cell(row=13, column=2, value="Client")
    ff.cell(row=45, column=2, value="Single")
    ff.cell(row=134, column=2, value=ext_life)
    ff.cell(row=135, column=2, value=ext_tpd)
    ff.cell(row=136, column=2, value=ext_ip)
    ff.cell(row=137, column=2, value=ext_trauma)

    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])

    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])

    wb.save(path)


def test_standalone_external_life_tpd_detected(failures):
    # The real client's shape: external Life+TPD, no fund-column entry at all.
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, ext_life="Yes", ext_tpd="Yes")
        with open(path, "rb") as f:
            data, cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        cover_list = data.get("{{CurrentCoverTypesList}}", "")
        if cover_list != "Life and TPD":
            failures.append(f"expected CurrentCoverTypesList='Life and TPD', got {cover_list!r}")
        if not cond.get("DeleteifNoCurrentUnderwrittenInsurance") is False:
            # DeleteifNoCurrentUnderwrittenInsurance should be False (i.e. don't
            # delete the underwritten-cover content) since she DOES have cover.
            failures.append("expected DeleteifNoCurrentUnderwrittenInsurance=False "
                             "(standalone external Life/TPD should count as underwritten cover)")


def test_no_current_cover_gives_empty_list(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path)  # all "No"
        with open(path, "rb") as f:
            data, cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        cover_list = data.get("{{CurrentCoverTypesList}}", "")
        if cover_list != "":
            failures.append(f"expected an empty CurrentCoverTypesList for a client with no cover, got {cover_list!r}")


def test_life_tpd_ip_all_three(failures):
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "ff.xlsx"
        _build_ff(path, ext_life="Yes", ext_tpd="Yes", ext_ip="Yes")
        with open(path, "rb") as f:
            data, cond = soatool.read_fact_finder(f.read(), "Balanced", False)
        cover_list = data.get("{{CurrentCoverTypesList}}", "")
        if cover_list != "Life, TPD and Income Protection":
            failures.append(f"expected 'Life, TPD and Income Protection', got {cover_list!r}")


def test_scenario_library_has_no_hardcoded_cover_list(failures):
    from docx import Document
    doc = Document(str(REPO_ROOT / "newsoatool" / "scenario_library.docx"))
    for p in doc.paragraphs:
        for phrase in ("Life, TPD and Income Protection cover",
                       "Life, TPD, Income Protection and Trauma cover",
                       "Life, TPD, Income Protection and Trauma Cover",
                       "all three insurance components"):
            if phrase in p.text:
                failures.append(f"scenario_library.docx still contains hardcoded phrase: {phrase!r}")


def main():
    failures = []
    test_standalone_external_life_tpd_detected(failures)
    test_no_current_cover_gives_empty_list(failures)
    test_life_tpd_ip_all_three(failures)
    test_scenario_library_has_no_hardcoded_cover_list(failures)

    if failures:
        print("FAIL: current-cover-types dynamic-list acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: current-cover-types dynamic-list acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
