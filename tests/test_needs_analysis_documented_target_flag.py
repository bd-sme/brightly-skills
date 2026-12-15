#!/usr/bin/env python3
"""
Acceptance test (2026-09-16) for surfacing a client-documented target note
inline in the SOA's needs-analysis table.

Found on Graham Milne: Strategy A (DIME) returned $0 for both Life and TPD --
his $398,643.71 super balance alone nets the calculated need to zero -- which
would mean recommending NO cover at all, down from his current $200,000 Life
/ $56,000 TPD, and directly contradicting his explicit request for cover
matched to his mortgage. A life_target_note/tpd_target_note was recorded
(the existing documented-target mechanism) and validate_inscalc.py's
V11_DOCUMENTED_TARGET gate correctly fired CONFIRM on it -- but that only
ever reached the results JSON / changelog. The generated SOA itself showed
"Assessed life insurance cover $0" with NO indication whatsoever that this
contradicted a recorded client-stated target -- a paraplanner reviewing only
the document (not the separate gate output) had no way to see it.

build_needs_analysis_table_elements() now renders a highlighted
"Brightly Review" row directly under the Life/TPD assessed-cover row
whenever that cover's documented_target_note is non-empty.

Run: python3 tests/test_needs_analysis_documented_target_flag.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool as st  # noqa: E402


def _table_xml(ins):
    from lxml import etree
    els = st.build_needs_analysis_table_elements(ins, no_trauma=True)
    if not els:
        return ""
    return etree.tostring(els[0]).decode("utf-8")


def test_flag_appears_when_life_target_note_present(failures):
    ins = {
        "strategy_a": {"life_recommended": 0, "tpd_recommended": 0},
        "life": {"strategy_a_dime": {
            "d_debts": 135000, "i_income_pv": 0, "m_mortgage": 135000, "e_expenses": 0,
            "less_existing": 398644, "cover_required": 0,
            "documented_target_note": "Client stated: cover matched to the $135,000 mortgage.",
        }},
        "tpd": {"strategy_a_needs": {"cover_required": 0, "documented_target_note": ""}},
    }
    xml = _table_xml(ins)
    if "Brightly Review" not in xml:
        failures.append("expected a Brightly Review flag row when a life documented "
                         "target note is present")
    if "cover matched to the" not in xml:
        failures.append("expected the actual note text to appear in the flag row")


def test_flag_appears_independently_for_tpd(failures):
    ins = {
        "strategy_a": {"life_recommended": 500000, "tpd_recommended": 0},
        "life": {"strategy_a_dime": {"cover_required": 500000, "documented_target_note": ""}},
        "tpd": {"strategy_a_needs": {"cover_required": 0,
                "documented_target_note": "Client wants TPD matched to $56,000 existing cover."}},
    }
    xml = _table_xml(ins)
    if "Brightly Review" not in xml or "56,000" not in xml:
        failures.append("expected a Brightly Review flag row for TPD's own documented "
                         "target note, independent of Life")


def test_no_flag_when_no_target_note(failures):
    """The common case -- no documented target at all -- must render exactly as
    before, with no stray flag row."""
    ins = {
        "strategy_a": {"life_recommended": 500000, "tpd_recommended": 400000},
        "life": {"strategy_a_dime": {"cover_required": 500000, "documented_target_note": ""}},
        "tpd": {"strategy_a_needs": {"cover_required": 400000, "documented_target_note": ""}},
    }
    xml = _table_xml(ins)
    if "Brightly Review" in xml:
        failures.append("expected no flag row when neither cover has a documented target note")


def test_no_flag_when_note_field_absent_entirely(failures):
    """Older/partial results dicts without the key at all must not raise and
    must not flag."""
    ins = {
        "strategy_a": {"life_recommended": 500000, "tpd_recommended": 400000},
        "life": {"strategy_a_dime": {"cover_required": 500000}},
        "tpd": {"strategy_a_needs": {"cover_required": 400000}},
    }
    xml = _table_xml(ins)
    if "Brightly Review" in xml:
        failures.append("expected no flag row when documented_target_note is absent entirely")


def main():
    failures = []
    test_flag_appears_when_life_target_note_present(failures)
    test_flag_appears_independently_for_tpd(failures)
    test_no_flag_when_no_target_note(failures)
    test_no_flag_when_note_field_absent_entirely(failures)

    if failures:
        print("FAIL: needs-analysis documented-target flag acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: needs-analysis documented-target flag acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
