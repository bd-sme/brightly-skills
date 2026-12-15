#!/usr/bin/env python3
"""
newsoatool: the "another industry fund" example never names the client's own fund (2026-11-17).

The template's "Other Superannuation Strategies Considered" says "Moving to Another Industry Super Fund
(e.g., Aware Super)". For a client whose current fund IS Aware Super, that example named the fund they
were leaving. The example now skips any fund the client holds.

Run: python3 tests/test_soatool_alt_fund_example.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
import soatool  # noqa: E402
from docx import Document  # noqa: E402

TEMPLATE = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"


def main():
    failures = []
    cases = [("Aware super", "AustralianSuper"), ("Aware Super Future Saver", "AustralianSuper"),
             ("CBUS", "Aware Super"), ("", "Aware Super"),
             (["Aware Super", "AustralianSuper"], "HESTA")]
    for funds, want in cases:
        got = soatool.alternative_fund_example(funds)
        if got != want:
            failures.append(f"{funds!r}: example {got!r}, expected {want!r}")
    doc = Document(str(TEMPLATE))
    if soatool.swap_alternative_fund_example(doc, "CBUS") != 0:
        failures.append("a Cbus client should keep the template example unchanged")
    n = soatool.swap_alternative_fund_example(doc, "Aware super")
    text = "\n".join(p.text for p in doc.paragraphs) + "\n".join(
        p.text for t in doc.tables for r in t.rows for c in r.cells for p in c.paragraphs)
    if n < 1 or "(e.g., Aware Super)" in text or "(e.g., AustralianSuper)" not in text:
        failures.append(f"an Aware client still gets 'e.g., Aware Super' in the template (changed {n})")
    for f in failures:
        print("FAIL", f, file=sys.stderr)
    print("PASS: newsoatool alternative fund example" if not failures else f"{len(failures)} failure(s)")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
