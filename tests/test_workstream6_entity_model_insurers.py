#!/usr/bin/env python3
"""
Acceptance test for Workstream 6e (2026-09-02): the entity model on real Fact
Finder data. A fund-name-slot column whose value matches a known insurer (TAL,
Zurich, NEOS, AIA, MLC, OnePath, MetLife, ClearView, Resolution Life) must be
reclassified as a standalone policy, never a second super fund, regardless of
balance — this is the exact real-world shape that produced "Mercer Super Trust,
TAL Insurance" as a single current-fund string (the Lange incident). Also covers
CurrentInsurer resolving from the entity model even with no cover-summary
document, and PDF support in read_existing_cover_summary().

Whitfield's fixture now models this directly (case.DELIBERATE_GAPS
["insurer_listed_as_extra_fund_row"]): the Fact Finder's second fund-name slot
holds "TAL", with the external policy's Life/TPD figures against it.

Run: python3 tests/test_workstream6_entity_model_insurers.py
"""
import re
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"


def test_is_known_insurer(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import entity_model

    for name in ("TAL", "TAL Insurance", "zurich", "NEOS Protection",
                 "Resolution Life", "ClearView"):
        if not entity_model.is_known_insurer(name):
            failures.append(f"expected {name!r} to be recognised as a known insurer")
    for name in ("Mercer Super Trust", "AustralianSuper", "", None,
                 "Metropolitan Life"):  # substring trap for "MetLife"
        if entity_model.is_known_insurer(name):
            failures.append(f"expected {name!r} to NOT be recognised as a known insurer")


def test_whitfield_ff_reclassifies_tal_as_policy_not_fund(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    ff_path = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    if not ff_path.exists():
        failures.append(f"Whitfield Fact Finder not found at {ff_path}")
        return

    with open(ff_path, "rb") as f:
        data, _cond = soatool.read_fact_finder(f.read(), "High Growth", False)

    current_funds = (data.get("{{CurrentSuperFunds}}") or "")
    if re.search(r"\bTAL\b", current_funds):
        failures.append(f"'Mercer Super Trust, TAL Insurance'-style string must be "
                         f"impossible to produce — {{CurrentSuperFunds}} contains "
                         f"'TAL': {current_funds!r}")

    reclassified = data.get("_insurer_fund_column_policies") or []
    if not any(p["insurer"] == "TAL" for p in reclassified):
        failures.append(f"expected TAL to be reclassified as a standalone policy "
                         f"from the Fact Finder's fund-name column, got: "
                         f"{reclassified!r}")


def test_pdf_cover_summary_reading(failures):
    """A Certificate of Currency PDF (Lange's real shape) must still resolve an
    insurer and sum insured via pdftotext/pypdf — built here as a standalone
    synthetic PDF (not part of Whitfield's canonical fixture, to avoid disturbing
    the existing dual-policy docx cover-summary test coverage)."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    try:
        from reportlab.pdfgen import canvas
    except ImportError:
        failures.append("reportlab not available — cannot build the synthetic "
                         "PDF for this test")
        return

    import io
    buf = io.BytesIO()
    c = canvas.Canvas(buf)
    c.drawString(72, 750, "Certificate of Currency")
    c.drawString(72, 730, "Insurer: TAL Life Limited")
    c.drawString(72, 710, "Policy Number: 1746733")
    c.drawString(72, 690, "Life sum insured: $1,200,000")
    c.drawString(72, 670, "TPD sum insured: $1,200,000")
    c.save()
    pdf_bytes = buf.getvalue()

    insurer, raw_policies = soatool.read_existing_cover_summary(
        pdf_bytes, path="Policy 1746733 Certificate of Currency.pdf")
    if insurer.upper() != "TAL":
        failures.append(f"expected the PDF reader to resolve insurer 'TAL', got {insurer!r}")
    if not raw_policies:
        failures.append("expected at least one raw policy dict from the PDF reader")
        return
    pol = raw_policies[0]
    if pol.get("life_sum_insured") != 1200000.0:
        failures.append(f"expected life_sum_insured=1200000.0, got {pol.get('life_sum_insured')!r}")
    if pol.get("tpd_sum_insured") != 1200000.0:
        failures.append(f"expected tpd_sum_insured=1200000.0, got {pol.get('tpd_sum_insured')!r}")


def main():
    failures = []
    test_is_known_insurer(failures)
    test_whitfield_ff_reclassifies_tal_as_policy_not_fund(failures)
    test_pdf_cover_summary_reading(failures)

    if failures:
        print("FAIL: Workstream 6e entity-model/insurer acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6e entity-model/insurer acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
