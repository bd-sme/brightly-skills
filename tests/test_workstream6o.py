#!/usr/bin/env python3
"""
Acceptance test for Workstream 6o (2026-09-06) — the recurring "for example,
your spouse" BDBN mistake found while triaging the 5 most recent real SOAs
with an Uploads/ folder. The master template hardcoded this example regardless
of marital status — three of the five real clients checked are single/de facto
with no spouse, and Brightly's own review annotation had already flagged the
sentence as wrong on two of them, but the sentence itself was never actually
fixed (it isn't gated by any conditional — the existing
[FLAG: wife/husband/partner/child] token is a SEPARATE mechanism for the
relationship field elsewhere in the document, not this example clause).

Fix: {{BeneficiaryExampleClause}} replaces the hardcoded clause in both
Master_SOA_Template.docx (newsoatool and legacy soatool) — derived from
{{MaritalStatus}} (the same field DeleteIfSingle/DeleteIfCouple already use)
via _beneficiary_example_clause(): married -> "spouse", de facto -> "de facto
partner", anything else -> dropped entirely (never guessed).

Run: python3 tests/test_workstream6o.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"


def test_resolver_married(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    got = soatool._beneficiary_example_clause("Married")
    if "your spouse" not in got or "de facto" in got:
        failures.append(f"expected a spouse example for 'Married', got {got!r}")


def test_resolver_de_facto(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    for variant in ("De facto", "de-facto", "DEFACTO"):
        got = soatool._beneficiary_example_clause(variant)
        if "de facto partner" not in got:
            failures.append(f"expected a de facto partner example for {variant!r}, got {got!r}")


def test_resolver_single_and_other_drops_clause(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    for status in ("Single", "Divorced", "Widowed", "Separated", "", None):
        got = soatool._beneficiary_example_clause(status)
        if got != "":
            failures.append(f"expected the clause dropped entirely for "
                             f"marital_status={status!r} (no partner to guess "
                             f"from), got {got!r}")


def test_legacy_soatool_has_the_same_fix(failures):
    sys.path.insert(0, str(REPO_ROOT / "soatool"))
    import soatool as legacy_soatool
    if not hasattr(legacy_soatool, "_beneficiary_example_clause"):
        failures.append("legacy soatool/soatool.py doesn't have "
                         "_beneficiary_example_clause — the 'just in case' port is missing")
        return
    if legacy_soatool._beneficiary_example_clause("Married") != soatool_married_expect():
        failures.append("legacy soatool's resolver disagrees with newsoatool's for 'Married'")


def soatool_married_expect():
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    return soatool._beneficiary_example_clause("Married")


def test_templates_no_longer_hardcode_the_clause(failures):
    import zipfile
    for label, path in [
        ("newsoatool", REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"),
        ("legacy soatool", REPO_ROOT / "soatool" / "Master_SOA_Template.docx"),
    ]:
        if not path.exists():
            failures.append(f"{label}: Master_SOA_Template.docx not found")
            continue
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        if "for example, your spouse" in xml:
            failures.append(f"{label}: template still hardcodes 'for example, your spouse'")
        if "{{BeneficiaryExampleClause}}" not in xml:
            failures.append(f"{label}: template is missing the new "
                             f"{{{{BeneficiaryExampleClause}}}} marker")


def test_real_generation_renders_spouse_example_for_married_client(failures):
    """Exercise the actual code path end-to-end via _run_generate — Whitfield is
    Married in the synthetic fixture (tests/fixtures/synthetic/case.py)."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    from docx import Document

    ff_path = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    template_path = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
    if not ff_path.exists() or not template_path.exists():
        failures.append("Whitfield Fact Finder or Master_SOA_Template.docx not found")
        return

    with tempfile.TemporaryDirectory() as tmp:
        config = {
            "fact_finder": str(ff_path),
            "soa_template": str(template_path),
            "risk_profile": "High Conviction",
            "model": "High Conviction",
            "platform": "Pearl X",
            "scenario": "2",
            "rollover_type": "Partial",
            "output_dir": tmp,
        }
        soatool._run_generate(config)
        soa_candidates = list(Path(tmp).glob("SOA_Draft_*.docx"))
        if not soa_candidates:
            failures.append("no SOA draft produced by _run_generate")
            return
        doc = Document(str(soa_candidates[0]))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        if "{{BeneficiaryExampleClause}}" in full_text:
            failures.append("raw {{BeneficiaryExampleClause}} marker leaked into the "
                             "generated SOA — resolver did not run")
        if "for example, your spouse" not in full_text:
            failures.append("expected 'for example, your spouse' for Whitfield "
                             "(Married in the synthetic fixture) but it's missing")


def main():
    failures = []
    test_resolver_married(failures)
    test_resolver_de_facto(failures)
    test_resolver_single_and_other_drops_clause(failures)
    test_legacy_soatool_has_the_same_fix(failures)
    test_templates_no_longer_hardcode_the_clause(failures)
    test_real_generation_renders_spouse_example_for_married_client(failures)

    if failures:
        print("FAIL: Workstream 6o acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6o acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
