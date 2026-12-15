#!/usr/bin/env python3
"""
Regression test (2026-09-28, Omri Roets) for a per-insurer block-boundary bug in
read_omnilife_quote().

The function assumed every insurer's comparison block is exactly 9 tables long
(Life, TPD, Trauma, Income Protection, Premium breakdown, Score breakdown, Sum
Insured projection, Premium projection, Crossover) and sliced tables[2:] with a
fixed TABLES_PER_INSURER=9 stride. OMNILife only emits tables for the cover
types actually quoted, so an IP-only comparison (no Life/TPD/Trauma tables at
all) produces a 6-table block per insurer, not 9. The fixed stride then bled
tables from one insurer's block into the next -- for 3 insurers it lost the
third insurer's data entirely and merged parts of the other two.

This ALSO silently mis-sliced a real Life+TPD+IP quote (8-table blocks, no
Trauma) the same way -- undetected there only because the three insurers
being compared happened to quote numerically IDENTICAL sum-insured/waiting/
benefit-period figures (a deliberate like-for-like comparison), so bleeding a
table in from the wrong insurer produced indistinguishable results. This test
builds a synthetic IP-only, 2-insurer comparison with DELIBERATELY DIFFERENT
per-insurer figures, so any block-boundary bleed-through is directly visible
as a wrong value rather than masked by coincidence.

Fixed by detecting block boundaries dynamically (a new block starts each time
the same first-table label recurs) instead of assuming a fixed table count.

Run: python3 tests/test_omnilife_ip_only_block_boundaries.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402

from docx import Document


def _table(doc, rows):
    tbl = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            tbl.rows[r].cells[c].text = str(val)
    return tbl


def _build_ip_only_quote(insurers):
    """Build a synthetic IP-only OMNILife comparison: Table 0 client details,
    Table 1 summary, then one 6-table block per insurer (Income Protection,
    Product, Score breakdown, Sum Insured projection, Premium projection,
    Crossover) -- deliberately NO Life/TPD/Trauma tables, matching a real
    IP-only quote's actual shape."""
    doc = Document()
    doc.add_heading("Insurance Comparison", level=1)

    _table(doc, [["Client", "Test Client"], ["Date of birth", "01/01/1980"], ["State", "QLD"]])
    doc.add_paragraph("")

    summary_rows = [["Rank", "Policy Name", "Yearly Premium", "Feature Score"]]
    for i, ins in enumerate(insurers, start=1):
        summary_rows.append([str(i), ins["name"], f"${ins['premium']:,.2f}", str(ins["score"])])
    _table(doc, summary_rows)
    doc.add_paragraph("")

    for ins in insurers:
        _table(doc, [
            ["Income Protection", "Detail"],
            ["Monthly Benefit", f"${ins['ip_monthly']:,.0f}"],
            ["Waiting Period", ins["waiting_period"]],
            ["Benefit Period", ins["benefit_period"]],
        ])
        doc.add_paragraph("")
        _table(doc, [
            ["Product", "Covered Needs", "Yearly Super", "Yearly Non Super", "Yearly Premium"],
            ["Premium before rellover", "IP", "$0.00", f"${ins['premium_before_rollover']:,.2f}",
             f"${ins['premium_before_rollover']:,.2f}"],
            ["Total", "IP", "$0.00", f"${ins['premium']:,.2f}", f"${ins['premium']:,.2f}"],
        ])
        doc.add_paragraph("")
        _table(doc, [["Score breakdown", "Detail"], ["Overall", str(ins["score"])]])
        doc.add_paragraph("")
        _table(doc, [["Sum Insured projection", "Year 1"], ["IP", f"${ins['ip_monthly']:,.0f}"]])
        doc.add_paragraph("")
        _table(doc, [["Total Yearly Premium Projection", "Year 1"], ["IP", f"${ins['premium']:,.2f}"]])
        doc.add_paragraph("")
        _table(doc, [["Age", "Cumulative"], ["1", f"${ins['premium']:,.2f}"]])
        doc.add_paragraph("")

    import io
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


INSURERS = [
    {"name": "AlphaLife", "premium": 500.00, "premium_before_rollover": 588.00, "score": 70,
     "ip_monthly": 4000, "waiting_period": "30 days", "benefit_period": "To age 65"},
    {"name": "BetaCover", "premium": 900.00, "premium_before_rollover": 1050.00, "score": 85,
     "ip_monthly": 7000, "waiting_period": "60 days", "benefit_period": "2 years"},
    {"name": "GammaProtect", "premium": 1300.00, "premium_before_rollover": 1500.00, "score": 90,
     "ip_monthly": 9000, "waiting_period": "90 days", "benefit_period": "5 years"},
]


def test_all_insurers_detected(failures):
    quote_bytes = _build_ip_only_quote(INSURERS)
    result = soatool.read_omnilife_quote(quote_bytes)
    candidates = result.get("_recommended_insurer_candidates", [])
    if len(candidates) != 3:
        failures.append(f"expected all 3 insurers detected as candidates, got: {candidates!r}")


def test_third_insurer_own_data_not_lost(failures):
    """The original bug's fixed 9-table stride sliced tables[20:20] (empty) for
    the 3rd insurer of a 6-table-block quote, losing it entirely."""
    quote_bytes = _build_ip_only_quote(INSURERS)
    result = soatool.read_omnilife_quote(quote_bytes, recommended_override="GammaProtect")
    if result.get("{{RecommendedInsurer}}") != "GammaProtect":
        failures.append(f"expected GammaProtect resolvable as recommended, got: {result!r}")
    if result.get("{{r3}}") != "$9,000":
        failures.append(f"expected GammaProtect's own IP monthly benefit ($9,000), "
                         f"got: {result.get('{{r3}}')!r}")
    if result.get("{{waitingperiod}}") != "90 days":
        failures.append(f"expected GammaProtect's own waiting period (90 days), "
                         f"got: {result.get('{{waitingperiod}}')!r}")


def test_no_bleed_between_insurers(failures):
    """The original bug bled tables from the adjacent insurer's block into each
    slice. Each insurer's r3/waitingperiod/benefitperiod must reflect its OWN
    figures, not a neighbour's."""
    quote_bytes = _build_ip_only_quote(INSURERS)
    expected = {
        "AlphaLife": ("$4,000", "30 days", "To age 65"),
        "BetaCover": ("$7,000", "60 days", "2 years"),
        "GammaProtect": ("$9,000", "90 days", "5 years"),
    }
    for name, (r3, wait, benefit) in expected.items():
        result = soatool.read_omnilife_quote(quote_bytes, recommended_override=name)
        if result.get("{{r3}}") != r3:
            failures.append(f"{name}: expected r3={r3!r}, got {result.get('{{r3}}')!r}")
        if result.get("{{waitingperiod}}") != wait:
            failures.append(f"{name}: expected waitingperiod={wait!r}, got {result.get('{{waitingperiod}}')!r}")
        if result.get("{{benefitperiod}}") != benefit:
            failures.append(f"{name}: expected benefitperiod={benefit!r}, got {result.get('{{benefitperiod}}')!r}")


def test_no_life_tpd_fields_fabricated(failures):
    """An IP-only quote has no Life/TPD tables at all -- r1/r2 must stay empty,
    never fabricated from a neighbouring insurer's IP or premium table."""
    quote_bytes = _build_ip_only_quote(INSURERS)
    result = soatool.read_omnilife_quote(quote_bytes, recommended_override="BetaCover")
    if result.get("{{r1}}"):
        failures.append(f"expected no Life sum insured (r1) for an IP-only quote, got: {result.get('{{r1}}')!r}")
    if result.get("{{r2}}"):
        failures.append(f"expected no TPD sum insured (r2) for an IP-only quote, got: {result.get('{{r2}}')!r}")


def main():
    failures = []
    test_all_insurers_detected(failures)
    test_third_insurer_own_data_not_lost(failures)
    test_no_bleed_between_insurers(failures)
    test_no_life_tpd_fields_fabricated(failures)

    if failures:
        print("FAIL: OMNILife IP-only block-boundary acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: OMNILife IP-only block-boundary acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
