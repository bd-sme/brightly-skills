#!/usr/bin/env python3
"""
Regression test (2026-09-22): found while fixing the CurrentCoverTypesList bug.
scenario_library.docx's first scenario block opened with a literal
"{{DeleteIfNoUnderwrittenCover}} " marker that had NO matching
"{{EndDeleteIfNoUnderwrittenCover}}" anywhere in the document, and no
corresponding conditional key registered in soatool.py at all (the real,
registered key for this purpose is "DeleteifNoCurrentUnderwrittenInsurance" --
a different name). Because the marker was never recognised, it always fell
through to the generic "leftover structural marker" cleanup pass instead of
being cleanly deleted -- which reordered the paragraph's runs and produced
"Accendo Insurance You hold personal underwritten insurance with , including
Life and TPD cover." (the insurer name jumping to the front, its rightful slot
left blank) on a real client's SOA.

This is independent of the CurrentCoverTypesList fix -- it reproduced
identically before AND after that fix, since it's really about the fallback
cleanup path always firing for this orphaned marker, not about what value
ends up in the sentence.

Fixed by removing the dangling, unpaired marker text entirely (there is no
matching end tag to build a real conditional around).

Run: python3 tests/test_orphaned_underwritten_cover_marker.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_no_orphaned_marker_in_scenario_library(failures):
    from docx import Document
    doc = Document(str(REPO_ROOT / "newsoatool" / "scenario_library.docx"))
    full_text = "\n".join(p.text for p in doc.paragraphs)
    if "DeleteIfNoUnderwrittenCover" in full_text:
        failures.append("scenario_library.docx still contains the orphaned, "
                         "unpaired 'DeleteIfNoUnderwrittenCover' marker")


def test_underwritten_cover_sentence_intact(failures):
    from docx import Document
    doc = Document(str(REPO_ROOT / "newsoatool" / "scenario_library.docx"))
    found = False
    for p in doc.paragraphs:
        if p.text.strip().startswith("You hold personal underwritten insurance with {{CurrentInsurer}}"):
            found = True
            if "{{CurrentCoverTypesList}}" not in p.text:
                failures.append(f"expected {{{{CurrentCoverTypesList}}}} in the sentence, got: {p.text!r}")
    if not found:
        failures.append("could not find the 'You hold personal underwritten insurance with "
                         "{{CurrentInsurer}}' sentence at all -- may have been corrupted")


def main():
    failures = []
    test_no_orphaned_marker_in_scenario_library(failures)
    test_underwritten_cover_sentence_intact(failures)

    if failures:
        print("FAIL: orphaned underwritten-cover marker acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: orphaned underwritten-cover marker acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
