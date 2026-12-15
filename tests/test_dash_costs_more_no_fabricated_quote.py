#!/usr/bin/env python3
"""
Regression test (2026-09-18): found on Aaron Hogan's real SOA. Whenever the
recommended DASH platform costs more than the client's current fund, the
Master SOA template's "Further note" block unconditionally asserted:
"In your conversation with our adviser, you indicated that you are open to
paying higher fees..." and "...you explicitly stated a preference for having
your superannuation managed by your adviser..." -- regardless of whether the
client actually said anything like that.

Aaron explicitly told the adviser the opposite: he repeatedly questioned the
value of paid advice over staying with an industry fund, and said it would
only be worthwhile "if it's going to mean a huge amount of more money at
retirement." The template's hardcoded claim would have misrepresented his
own recorded position back to him in his own advice document.

Fixed by replacing the fabricated client-quote with a red [FLAG] placeholder
for the adviser to fill in the client's actual stated reason, and softening
the second sentence to avoid asserting a specific unverified client
statement.

Run: python3 tests/test_dash_costs_more_no_fabricated_quote.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))

from docx import Document

FABRICATED_PHRASES = (
    "you indicated that you are open to paying higher fees",
    "you explicitly stated a preference for having your superannuation managed by your adviser",
)


def _check_template(path, failures):
    doc = Document(path)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    for phrase in FABRICATED_PHRASES:
        if phrase in full_text:
            failures.append(f"{path}: still contains fabricated client-quote phrase: {phrase!r}")
    if "[FLAG: adviser to confirm" not in full_text:
        failures.append(f"{path}: expected a red [FLAG: adviser to confirm ...] placeholder "
                         "in the DASH-costs-more note, but none was found")


def test_newsoatool_template_has_no_fabricated_quote(failures):
    _check_template(str(REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"), failures)


def test_soatool_template_has_no_fabricated_quote(failures):
    _check_template(str(REPO_ROOT / "soatool" / "Master_SOA_Template.docx"), failures)


def main():
    failures = []
    test_newsoatool_template_has_no_fabricated_quote(failures)
    test_soatool_template_has_no_fabricated_quote(failures)

    if failures:
        print("FAIL: dash-costs-more no-fabricated-quote acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: dash-costs-more no-fabricated-quote acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
