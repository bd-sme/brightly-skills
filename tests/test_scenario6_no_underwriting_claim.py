#!/usr/bin/env python3
"""
Regression test (2026-09-23, Anthony Calvin) for a false-claim bug in
scenario_library.docx's Scenario 6 block ("Group cover -> Opt-In, no new
underwriting" -- a client keeps their default/group cover as-is and declined
an insurance review, so a $10,000 balance is retained purely to keep that
existing cover from lapsing).

Scenario 6's "Recommendation 4" paragraph was copy-pasted verbatim from
Scenario 1's ("Group cover -> Apply for new underwritten cover") equivalent
paragraph, and kept the clause "...while you apply for an underwritten
insurance policy." Scenario 6 has no new underwriting application at all --
the client explicitly declined a review -- so this falsely told the client an
underwriting application was in progress. Found on a real client (Anthony
Calvin) whose SOA was generated under Scenario 6.

Fixed by dropping the false clause in Scenario 6's copy only (paragraph 784
in both newsoatool/ and soatool/'s scenario_library.docx); Scenario 1's own
paragraph (13), where the "apply for an underwritten insurance policy" claim
is genuinely true, is untouched.

Run: python3 tests/test_scenario6_no_underwriting_claim.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent

FALSE_CLAUSE = "while you apply for an underwritten insurance policy"


def test_scenario6_paragraph_has_no_false_underwriting_claim(failures):
    from docx import Document
    for rel in ("newsoatool/scenario_library.docx", "soatool/scenario_library.docx"):
        doc = Document(str(REPO_ROOT / rel))
        texts = [p.text for p in doc.paragraphs]
        # Locate the Scenario6 "Recommendation 4" paragraph by its stable prefix
        # rather than a hardcoded index, in case the library is re-ordered.
        scenario6_start = next((i for i, t in enumerate(texts) if t.strip() == "{{Scenario6a}}"), None)
        scenario6_end = next((i for i, t in enumerate(texts) if t.strip() == "{{Scenario6e}}"), None)
        if scenario6_start is None or scenario6_end is None:
            failures.append(f"{rel}: could not locate Scenario6 block bounds")
            continue
        block_text = "\n".join(texts[scenario6_start:scenario6_end])
        if "Maintain" in block_text and "balance of $10,000" not in block_text:
            failures.append(f"{rel}: Scenario6 block no longer mentions the $10,000 retention recommendation")
        if FALSE_CLAUSE in block_text:
            failures.append(f"{rel}: Scenario6 still falsely claims the client is applying for "
                             f"an underwritten insurance policy")


def test_scenario1_paragraph_unaffected(failures):
    """Regression guard: Scenario 1's genuinely-true version of this clause must survive."""
    from docx import Document
    for rel in ("newsoatool/scenario_library.docx", "soatool/scenario_library.docx"):
        doc = Document(str(REPO_ROOT / rel))
        texts = [p.text for p in doc.paragraphs]
        scenario1_start = next((i for i, t in enumerate(texts) if t.strip() == "{{Scenario1a}}"), None)
        scenario1_end = next((i for i, t in enumerate(texts) if t.strip() == "{{Scenario1e}}"), None)
        if scenario1_start is None or scenario1_end is None:
            failures.append(f"{rel}: could not locate Scenario1 block bounds")
            continue
        block_text = "\n".join(texts[scenario1_start:scenario1_end])
        if FALSE_CLAUSE not in block_text:
            failures.append(f"{rel}: Scenario1's own (genuinely true) underwriting-application "
                             f"clause was unexpectedly removed")


def main():
    failures = []
    test_scenario6_paragraph_has_no_false_underwriting_claim(failures)
    test_scenario1_paragraph_unaffected(failures)

    if failures:
        print("FAIL: scenario6 no-underwriting-claim acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: scenario6 no-underwriting-claim acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
