#!/usr/bin/env python3
"""
Acceptance tests for Workstream 4b (computed tables), pointed at the synthetic
Whitfield case. Regenerate the fixture first if these fail unexpectedly:

    python3 tests/fixtures/synthetic/generate_synthetic_case.py

Covers:
  1. Commission = rate x premium, then licensee split — both the Brightday-standard
     default rates and a custom config override.
  2. SOA ongoing fee ({{zzz}}) equals the OFA's annual ({{zzz}}) and monthly
     ({{zzzMonthly}} == annual/12) figures — both documents are generated from the
     same read_fact_finder() data dict, so this also guards against that architecture
     changing silently.
  3. The platform-cost vs total-cost sentence renders with the correct $ figures and
     respects the "remove boilerplate when total cost is higher" rule (only one of the
     two DASH-cost boilerplate notes survives, matching dash_costs_more).
  4. {{, ⚑ ADVISER body text (unresolved template notes), and [FLAG: counts in the
     generated Whitfield SOA draft — per the 2026-09-01 pre-commit requirement, these
     counts are also recorded in the commit message for this workstream.

Run: python3 tests/test_workstream4b_computed_tables.py
"""
import io
import re
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
NEWSOATOOL_DIR = REPO_ROOT / "newsoatool"
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
OUTPUT_DIR = WHITFIELD / "Brightly"


def _latest(pattern):
    candidates = sorted(OUTPUT_DIR.glob(pattern), key=lambda p: p.stat().st_mtime)
    return candidates[-1] if candidates else None


SOA_PATH = _latest("SOA_Draft_*.docx")
OFA_PATH = _latest("OFA_Draft_*.docx")

sys.path.insert(0, str(NEWSOATOOL_DIR))
sys.path.insert(0, str(REPO_ROOT / "tests" / "fixtures" / "synthetic"))


def _all_text(doc):
    def walk(container):
        for p in container.paragraphs:
            yield p.text
        for t in container.tables:
            for row in t.rows:
                for c in row.cells:
                    yield from walk(c)
    return "\n".join(walk(doc))


def test_commission_math(failures):
    import soatool
    from docx import Document

    def _build_table(premium, pct_upfront, pct_licensee):
        doc = Document()
        tb = doc.add_table(rows=2, cols=3)
        tb.rows[0].cells[0].text = "Insurer"
        tb.rows[0].cells[1].text = "Premium"
        tb.rows[0].cells[2].text = "Upfront Commission"
        tb.rows[1].cells[0].text = "TAL"
        tb.rows[1].cells[1].text = f"${premium:,.2f}"
        tb.rows[1].cells[2].text = f"$0.0 p.a. ({pct_upfront}%)"
        return doc, tb

    # Default rates: 66% of premium
    doc, tb = _build_table(1000.0, 66, 10)
    n = soatool.fill_insurance_commissions(doc)
    if n != 1 or "$660.00" not in tb.rows[1].cells[2].text:
        failures.append(f"default-rate commission wrong: {tb.rows[1].cells[2].text!r}")

    # Custom rate via config-shaped dict: 50% of premium
    doc2, tb2 = _build_table(1000.0, 50, 10)
    n2 = soatool.fill_insurance_commissions(
        doc2, {"upfront_rate": 0.5, "ongoing_rate": 0.2, "licensee_split": 0.1})
    if n2 != 1 or "$500.00" not in tb2.rows[1].cells[2].text:
        failures.append(f"custom-rate commission wrong: {tb2.rows[1].cells[2].text!r}")

    # Licensee split of the upfront total (10% of the 66%-of-premium upfront commission)
    doc4 = Document()
    tb4 = doc4.add_table(rows=2, cols=4)
    tb4.rows[0].cells[0].text = "Insurer"
    tb4.rows[0].cells[1].text = "Premium"
    tb4.rows[0].cells[2].text = "Upfront Commission"
    tb4.rows[0].cells[3].text = "Upfront Commission"
    tb4.rows[1].cells[0].text = "TAL"
    tb4.rows[1].cells[1].text = "$1,000.00"
    tb4.rows[1].cells[2].text = "$0.0 p.a. (66%)"
    tb4.rows[1].cells[3].text = "$0.0 p.a. (10%)"
    soatool.fill_insurance_commissions(doc4)
    if "$66.00" not in tb4.rows[1].cells[3].text:
        failures.append(f"licensee-split (10% of upfront) wrong: {tb4.rows[1].cells[3].text!r}")


def test_soa_ofa_fee_consistency(failures):
    from docx import Document

    if not SOA_PATH or not OFA_PATH or not SOA_PATH.exists() or not OFA_PATH.exists():
        failures.append(f"SOA/OFA fixtures not found under {OUTPUT_DIR} — run "
                         f"tests/fixtures/synthetic/generate_synthetic_case.py first")
        return

    soa_text = _all_text(Document(str(SOA_PATH)))
    ofa_text = _all_text(Document(str(OFA_PATH)))

    # Both documents were built from the same data dict, so the exact same
    # {{zzz}}-substituted dollar string must appear verbatim in both.
    import soatool as _soatool  # noqa: F401 (import guard — ensures soatool importable here too)
    with open(WHITFIELD / "Fact_Finder_Whitfield.xlsx", "rb") as f:
        data, _cond = _soatool.read_fact_finder(f.read(), "High Growth", False, platform="Pearl X")
    annual_str = f"${float(data['{{zzz}}'].replace(',', '')):,.2f}" if data.get("{{zzz}}") else None
    monthly_str = f"${float(data['{{zzzMonthly}}'].replace(',', '')):,.2f}" if data.get("{{zzzMonthly}}") else None

    if not annual_str:
        failures.append("read_fact_finder() produced no {{zzz}} (ongoing fee) value at all")
        return

    if annual_str not in soa_text:
        failures.append(f"SOA draft does not contain the ongoing fee figure {annual_str!r}")
    if annual_str not in ofa_text:
        failures.append(f"OFA does not contain the annual fee figure {annual_str!r}")
    if monthly_str and monthly_str not in ofa_text:
        failures.append(f"OFA does not contain the monthly fee figure {monthly_str!r}")

    if annual_str and monthly_str:
        annual_val = float(annual_str.strip("$").replace(",", ""))
        monthly_val = float(monthly_str.strip("$").replace(",", ""))
        if abs(annual_val / 12 - monthly_val) > 0.01:
            failures.append(f"OFA monthly ({monthly_val}) is not annual/12 ({annual_val/12}): "
                             f"annual={annual_val}")


def test_platform_cost_sentence(failures):
    import soatool

    with open(WHITFIELD / "Fact_Finder_Whitfield.xlsx", "rb") as f:
        data, cond = soatool.read_fact_finder(f.read(), "High Growth", False, platform="Pearl X")

    for dash_costs_more, current, recommended in ((False, 3200.0, 2800.0), (True, 2500.0, 3100.0)):
        d = dict(data)
        d["_fee_current_total"] = current
        d["_fee_recommended_total"] = recommended
        c = dict(cond)
        c["DeleteIfDashCostsMore"] = (dash_costs_more is True)
        c["DeleteIfDashCheaper"] = (dash_costs_more is False)

        with open(NEWSOATOOL_DIR / "Master_SOA_Template.docx", "rb") as f:
            tpl = f.read()
        soa_out, _missing = soatool.process_soa(tpl, d, c, scenario_library=None, scenario_num="")
        from docx import Document
        text = _all_text(Document(io.BytesIO(soa_out.getvalue())))

        expected = (f"estimated at ${recommended:,.0f} p.a., compared to ${current:,.0f} p.a.")
        if expected not in text:
            failures.append(f"platform-cost sentence missing/wrong for "
                             f"dash_costs_more={dash_costs_more}: expected {expected!r}")

        # Exactly one of the two static boilerplate notes should survive.
        has_cheaper_note = "more cost-effective compared to maintaining" in text
        has_costs_more_note = "tailored active portfolio management" in text
        if dash_costs_more and has_cheaper_note:
            failures.append("dash_costs_more=True but the 'DASH cheaper' boilerplate is still present")
        if not dash_costs_more and has_costs_more_note:
            failures.append("dash_costs_more=False but the 'DASH costs more' boilerplate is still present")


def test_pre_commit_counts(failures):
    """Enforces the 2026-09-01 target: {{ = 0, non-flag brackets = 0, [FLAG:] < 10 — with
    the OMNILife quote and existing-cover-summary fixtures now in place (build_omnilife_
    quote.py, build_soa_and_ofa.py driving the real _run_generate() pipeline), Whitfield's
    draft should genuinely hit this, not just document a lower bound. Record the printed
    counts in the commit message."""
    if not SOA_PATH or not SOA_PATH.exists():
        failures.append(f"no SOA draft found under {OUTPUT_DIR} — run "
                         f"tests/fixtures/synthetic/generate_synthetic_case.py first")
        return
    from docx import Document
    text = _all_text(Document(str(SOA_PATH)))
    n_braces = text.count("{{")
    n_adviser = len(re.findall(r"⚑\s*adviser:", text, re.IGNORECASE))
    n_flags = text.count("[FLAG:")
    n_brackets = len([b for b in re.findall(r"\[[^\[\]]{4,}\]", text) if not b.startswith("[FLAG:")])
    flag_list = sorted(set(re.findall(r"\[FLAG:[^\]]*\]", text)))
    print(f"Whitfield SOA draft counts — {{{{: {n_braces}, ⚑ ADVISER body text: {n_adviser}, "
          f"brackets: {n_brackets}, [FLAG:: {n_flags} {flag_list}")
    if n_braces:
        failures.append(f"expected 0 raw {{{{ in the output, found {n_braces}")
    if n_brackets:
        failures.append(f"expected 0 non-[FLAG:] bracket placeholders, found {n_brackets}")
    if n_flags >= 10:
        failures.append(f"expected fewer than 10 [FLAG:] markers, found {n_flags}: {flag_list}")
    if n_adviser:
        failures.append(f"{n_adviser} raw '⚑ ADVISER:' body-text line(s) found — these should "
                         f"always render as an orange flag paragraph or be resolved, never "
                         f"survive as literal body text")


def main():
    failures = []
    test_commission_math(failures)
    test_soa_ofa_fee_consistency(failures)
    test_platform_cost_sentence(failures)
    test_pre_commit_counts(failures)

    if failures:
        print("FAIL: Workstream 4b acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 4b (computed tables) acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
