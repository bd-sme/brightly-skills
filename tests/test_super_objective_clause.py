#!/usr/bin/env python3
"""
Acceptance test (2026-09-16) for the objectives-list super-goal clause.

Found on Harper Hartley's SOA: the numbered objectives-list item ("Review your
current super situation and provide a strategy and plan to achieve the
superannuation goal outlined above.") was 100% static template text -- no
{{code}} placeholder at all -- so the skill had no way to reflect the client's
actual stated super goal there. Brightly had been hand-editing this exact
sentence directly in the generated .docx to splice the goal in, inconsistently
(present with the client's real wording in one paragraph, plain/generic in
this one) and never flagged for review since it bypassed every normal
placeholder path.

Master_SOA_Template.docx now carries a real {{SuperObjectiveClause}} placeholder
in that sentence. Covers:
  1. _build_super_objective_clause: a short, clean goal statement is folded into
     "the superannuation objective of X" (is_specific=True).
  2. Narrative-style goal text (KYC first/second-person write-up, quoted
     fragments, or simply long) falls back to the original generic wording
     and is NOT flagged -- reuses the same heuristic as _sanitize_goal_text,
     so it never splices unedited narrative into this short sentence.
  3. Blank/missing goal text also falls back, unflagged.
  4. _flag_super_objective_clause yellow-highlights the sentence and inserts a
     "Brightly Review" note ONLY when is_specific -- never for the fallback.
  5. The template placeholder exists exactly once, and the fallback wording
     it replaces is gone (regression guard against the phrase silently
     reverting to static, un-substitutable text).

Run: python3 tests/test_super_objective_clause.py
"""
import sys
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool as st  # noqa: E402


def test_clean_goal_becomes_specific_clause(failures):
    clean = ("finding the best possible performance while paying the least "
             "possible fees, with greater visibility into exactly where your "
             "money is invested rather than just a broad asset-class breakdown.")
    clause, specific = st._build_super_objective_clause(clean)
    if not specific:
        failures.append("expected a short, clean goal statement to be marked specific")
    if not clause.startswith("the superannuation objective of finding the best"):
        failures.append(f"expected the clause to fold the goal text in naturally, got: {clause!r}")
    if clause.rstrip().endswith(".."):
        failures.append(f"expected no double full stop, got: {clause!r}")


def test_narrative_goal_falls_back_unflagged(failures):
    narrative = (
        "You currently hold $79,776.01 with Aware Super in the High Growth option, "
        "and you said your main goals are finding the best performance and the least "
        "possible fees, you want to make sure you are not paying more in management "
        "fees than you need to, and you mentioned wanting more visibility into "
        "exactly where your money is invested.")
    clause, specific = st._build_super_objective_clause(narrative)
    if specific:
        failures.append("expected narrative-style KYC text to fall back, not be spliced in")
    if clause != "the superannuation goal outlined above":
        failures.append(f"expected the original generic wording, got: {clause!r}")


def test_blank_goal_falls_back(failures):
    for blank in ("", None, "   "):
        clause, specific = st._build_super_objective_clause(blank)
        if specific or clause != "the superannuation goal outlined above":
            failures.append(f"expected blank input {blank!r} to fall back unflagged, "
                             f"got ({clause!r}, {specific!r})")


def test_unresolved_code_falls_back(failures):
    """A raw {{code}} slipping through (e.g. an upstream resolution failure) must
    never be embedded verbatim into this sentence."""
    clause, specific = st._build_super_objective_clause("{{SuperGoal}}")
    if specific:
        failures.append("expected a raw {{code}} string to fall back, not be treated as specific")


def test_flag_highlights_only_when_specific(failures):
    from docx import Document
    template_path = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
    doc = Document(str(template_path))

    clause, specific = st._build_super_objective_clause(
        "finding the best possible performance while paying the least possible fees.")
    for p in doc.paragraphs:
        for r in p.runs:
            if "{{SuperObjectiveClause}}" in r.text:
                r.text = r.text.replace("{{SuperObjectiveClause}}", clause)

    flagged = st._flag_super_objective_clause(doc, clause, specific)
    if not flagged:
        failures.append("expected _flag_super_objective_clause to find and flag the clause")
        return

    target = next((p for p in doc.paragraphs if clause in p.text), None)
    if target is None:
        failures.append("expected to find the spliced-in clause in the document")
    else:
        from docx.enum.text import WD_COLOR_INDEX
        if not all(r.font.highlight_color == WD_COLOR_INDEX.YELLOW for r in target.runs if r.text):
            failures.append("expected every run in the clause paragraph to be yellow-highlighted")

    if not any("Brightly Review" in p.text and "auto-populated" in p.text for p in doc.paragraphs):
        failures.append("expected a Brightly Review note to be inserted for the specific clause")


def test_flag_is_noop_for_fallback(failures):
    """The generic fallback wording must never be highlighted/flagged -- there's
    nothing client-specific to check."""
    from docx import Document
    template_path = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
    doc = Document(str(template_path))

    fallback, specific = st._build_super_objective_clause("")
    for p in doc.paragraphs:
        for r in p.runs:
            if "{{SuperObjectiveClause}}" in r.text:
                r.text = r.text.replace("{{SuperObjectiveClause}}", fallback)

    flagged = st._flag_super_objective_clause(doc, fallback, specific)
    if flagged:
        failures.append("expected no flagging for the generic fallback wording")
    if any("Brightly Review" in p.text and "auto-populated" in p.text for p in doc.paragraphs):
        failures.append("expected no review note for the generic fallback wording")


def test_template_has_the_placeholder_exactly_once(failures):
    template_path = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
    with zipfile.ZipFile(template_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    count = xml.count("{{SuperObjectiveClause}}")
    if count != 1:
        failures.append(f"expected exactly 1 occurrence of {{{{SuperObjectiveClause}}}} in "
                         f"the master template, found {count}")
    if "the superannuation goal outlined above." in xml.replace("&#8217;", "'"):
        # The static sentence should no longer exist verbatim in the template --
        # it's now built at runtime via _build_super_objective_clause's fallback.
        failures.append("expected the old static sentence to be gone from the template "
                         "(replaced by the {{SuperObjectiveClause}} placeholder)")


def main():
    failures = []
    test_clean_goal_becomes_specific_clause(failures)
    test_narrative_goal_falls_back_unflagged(failures)
    test_blank_goal_falls_back(failures)
    test_unresolved_code_falls_back(failures)
    test_flag_highlights_only_when_specific(failures)
    test_flag_is_noop_for_fallback(failures)
    test_template_has_the_placeholder_exactly_once(failures)

    if failures:
        print("FAIL: super-objective-clause acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: super-objective-clause acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
