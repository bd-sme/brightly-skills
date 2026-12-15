#!/usr/bin/env python3
"""
Builds a synthetic OMNILife insurance quote comparison document, in the exact table
structure newsoatool.read_omnilife_quote() reads (see that function's docstring):
  Table 0  — client details
  Table 1  — comparison summary (name/premium/score per insurer)
  Tables 2+ — one 9-table block per insurer: Life, TPD, Trauma, Income Protection,
              Premium breakdown, Score breakdown, Sum Insured projection, Premium
              projection, Crossover (only the first 5 sub-tables are actually parsed;
              the rest exist so the block shape matches a real export).

One insurer only (Whitfield's case doesn't need an alternative-insurer comparison to
exercise the recommended-insurer resolution path this fixture exists for). Recommended
cover figures are set independently of the (deliberately stale) needs calculator —
this is the adviser's recommended quote, not a recalculation of the assessed need.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from case import CASE

from docx import Document


def _table(doc, rows):
    tbl = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            tbl.rows[r].cells[c].text = str(val)
    return tbl


def build(out_path):
    c = CASE["client"]
    full_name = f"{c['first_name']} {c['last_name']}"

    insurer = "TAL"
    life_sum = 700000
    tpd_sum = 700000
    ip_monthly = 6000
    premium_before_rollover = 3850.00
    premium_total = 3850.00
    feature_score = "87%"

    doc = Document()
    doc.add_heading(f"Insurance Comparison — {full_name}", level=1)

    # Table 0 — client details
    _table(doc, [["Client", full_name], ["Date of birth", c["dob"]], ["State", c["state"]]])
    doc.add_paragraph("")

    # Table 1 — comparison summary
    _table(doc, [
        ["Rank", "Policy Name", "Yearly Premium", "Feature Score"],
        ["1", insurer, f"${premium_total:,.2f}", feature_score],
    ])
    doc.add_paragraph("")

    # Insurer block — 9 tables
    _table(doc, [["Life", "Detail"], ["Sum Insured", f"${life_sum:,.0f}"]])
    doc.add_paragraph("")
    _table(doc, [["Total and Permanent Disablement", "Detail"], ["Sum Insured", f"${tpd_sum:,.0f}"]])
    doc.add_paragraph("")
    # No "Sum Insured" row — trauma is out of scope for this case (case.py scope["trauma"]
    # == "out"), so no trauma cover is being quoted/recommended. {{r4}} is left unresolved
    # by design wherever it appears outside a scenario/section this case doesn't splice in.
    _table(doc, [["Trauma Extension", "Detail"], ["Recommended", "Not scoped for this client"]])
    doc.add_paragraph("")
    _table(doc, [
        ["Income Protection", "Detail"],
        ["Monthly Benefit", f"${ip_monthly:,.0f}"],
        ["Waiting Period", "30 days"],
        ["Benefit Period", "To age 65"],
    ])
    doc.add_paragraph("")
    _table(doc, [
        ["Product", "Covered Needs", "Yearly Super", "Yearly Non Super", "Yearly Premium"],
        # "rellover" is the real OMNILife export's own typo (see read_omnilife_quote's
        # find_row(premium_rows, "Premium before re") — that search string only matches
        # the typo, not the correctly-spelled "rollover"). Reproduced deliberately so
        # this fixture exercises the parser exactly as a real export does.
        ["Premium before rellover", "Life/TPD/IP", "$0.00", f"${premium_before_rollover:,.2f}", f"${premium_before_rollover:,.2f}"],
        ["Total", "Life/TPD/IP", "$0.00", f"${premium_total:,.2f}", f"${premium_total:,.2f}"],
    ])
    doc.add_paragraph("")
    _table(doc, [["Score breakdown", "Detail"], ["Overall", feature_score]])
    doc.add_paragraph("")
    _table(doc, [["Sum Insured projection", "Year 1"], ["Life", f"${life_sum:,.0f}"]])
    doc.add_paragraph("")
    _table(doc, [["Premium projection", "Year 1"], ["Premium", f"${premium_total:,.2f}"]])
    doc.add_paragraph("")
    _table(doc, [["Crossover", "N/A"]])

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path


def build_three_insurer_no_marker(out_path):
    """2026-09-02 (Workstream 6f): the real-world shape that broke the Lange case —
    a quote comparing THREE insurers with NO 'recommended' marker anywhere in the
    document (no Rank column, no '(Recommended)' suffix on a policy name). Kept
    separate from build() above (Whitfield's canonical, unambiguous single-insurer
    quote used by the main pipeline) so this doesn't disturb existing coverage —
    used directly by test_workstream6_recommended_insurer.py to exercise the
    "ambiguous, require an adviser decision" path in read_omnilife_quote()."""
    c = CASE["client"]
    full_name = f"{c['first_name']} {c['last_name']}"

    insurers = [
        ("Zurich Wealth Protection - Partner PLUS", 700000, 700000, 6000, 3386.13, "77"),
        ("TAL Accelerated Protection", 700000, 700000, 6000, 3406.17, "78"),
        ("NEOS Protection", 700000, 700000, 6000, 3709.34, "82"),
    ]

    doc = Document()
    doc.add_heading(f"Insurance Comparison — {full_name}", level=1)
    _table(doc, [["Client", full_name], ["Date of birth", c["dob"]], ["State", c["state"]]])
    doc.add_paragraph("")

    # Table 1 — comparison summary. The real Lange document has a BLANK leading
    # column (no "Rank" text, no marker of any kind) ahead of Policy Name/Yearly
    # Premium/Feature Score — reproduced exactly here rather than dropping the
    # column outright, since a blank cell conveys no recommendation either way.
    _table(doc, [["", "Policy Name", "Yearly Premium", "Feature Score"]]
           + [["", name, f"${premium:,.2f}", score] for name, _, _, _, premium, score in insurers])
    doc.add_paragraph("")

    for name, life_sum, tpd_sum, ip_monthly, premium, score in insurers:
        _table(doc, [["Life", "Detail"], ["Sum Insured", f"${life_sum:,.0f}"]])
        doc.add_paragraph("")
        _table(doc, [["Total and Permanent Disablement", "Detail"], ["Sum Insured", f"${tpd_sum:,.0f}"]])
        doc.add_paragraph("")
        _table(doc, [["Trauma Extension", "Detail"], ["Recommended", "Not scoped for this client"]])
        doc.add_paragraph("")
        _table(doc, [
            ["Income Protection", "Detail"],
            ["Monthly Benefit", f"${ip_monthly:,.0f}"],
            ["Waiting Period", "30 days"],
            ["Benefit Period", "To age 65"],
        ])
        doc.add_paragraph("")
        _table(doc, [
            ["Product", "Covered Needs", "Yearly Super", "Yearly Non Super", "Yearly Premium"],
            ["Premium before rellover", "Life/TPD/IP", "$0.00", f"${premium:,.2f}", f"${premium:,.2f}"],
            ["Total", "Life/TPD/IP", "$0.00", f"${premium:,.2f}", f"${premium:,.2f}"],
        ])
        doc.add_paragraph("")
        _table(doc, [["Score breakdown", "Detail"], ["Overall", score]])
        doc.add_paragraph("")
        _table(doc, [["Sum Insured projection", "Year 1"], ["Life", f"${life_sum:,.0f}"]])
        doc.add_paragraph("")
        _table(doc, [["Premium projection", "Year 1"], ["Premium", f"${premium:,.2f}"]])
        doc.add_paragraph("")
        _table(doc, [["Crossover", "N/A"]])
        doc.add_paragraph("")

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path


if __name__ == "__main__":
    dest = sys.argv[1] if len(sys.argv) > 1 else \
        "tests/fixtures/synthetic/whitfield/Insurance Summary - Marcus Whitfield.docx"
    p = build(dest)
    print(f"OMNILife quote written: {p}")
