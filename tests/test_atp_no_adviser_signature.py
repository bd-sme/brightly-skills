#!/usr/bin/env python3
"""
Regression test (2026-10-30), owner decision: Brightday Statements of Advice do not
require the adviser's signature. The Authority to Proceed keeps the client's
Name / Signature / Date row only — no "Adviser" signature block — and the builder tool
(newsoatool/tools/apply_advice_blocks.py) must never add one back.

Run: python3 tests/test_atp_no_adviser_signature.py
"""
import subprocess
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
TPL = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
TOOL = REPO_ROOT / "newsoatool" / "tools" / "apply_advice_blocks.py"


def _blocks(path):
    from docx import Document
    from docx.oxml.ns import qn
    body = list(Document(str(path)).element.body)
    t = lambda e: "".join(x.text or "" for x in e.iter(qn("w:t")))
    adviser = [i for i, e in enumerate(body[:-1])
               if e.tag == qn("w:p") and t(e).strip() == "Adviser"
               and body[i + 1].tag == qn("w:tbl") and "Signature" in t(body[i + 1])]
    client = [e for e in body if e.tag == qn("w:tbl") and "{{ClientFullName}}" in t(e)
              and "Signature" in t(e)]
    return adviser, client


def test_template_has_client_signature_only(failures):
    adviser, client = _blocks(TPL)
    if adviser:
        failures.append("Master_SOA_Template.docx still has an adviser signature block in the ATP")
    if not client:
        failures.append("the client's signature row is missing from the ATP")


def test_builder_tool_does_not_add_it_back(failures):
    r = subprocess.run([sys.executable, str(TOOL), "--template", str(TPL), "--check"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if "no adviser signature (correct)" not in r.stdout:
        failures.append(f"apply_advice_blocks.py --check should report no adviser signature: {r.stdout[-300:]!r}")


def test_qacheck_is_told_not_to_flag_it(failures):
    # 2026-11-06: qacheck's reviewer kept raising the missing adviser signature as a
    # finding. Its "intended — do not flag" list must keep saying it's by design.
    ctx = (REPO_ROOT / "soa-compliance-check" / "references" / "brightday-context.md").read_text(encoding="utf-8")
    if "No adviser signature on advice documents — by design" not in ctx:
        failures.append("soa-compliance-check/references/brightday-context.md lost the "
                        "'no adviser signature — by design, do not flag' rule")


def main():
    failures = []
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
