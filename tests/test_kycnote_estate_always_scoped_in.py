#!/usr/bin/env python3
"""
Regression guard: kycnote's estate planning goal is ALWAYS scoped in.

Brightday policy: estate planning is always in scope, limited to superannuation
beneficiary nominations and advice to get (or review and update) a will. A real
run (2026-11-06) emitted "Estate Planning Goals — Not in Scope — not discussed as
advice: your focus was your super investment", because the generic "not discussed"
scope rule overrode it. newsoatool then read estate planning as OUT of scope.

build_kyc.py now fixes the estate label in code. This test feeds it the bad label
and checks that (1) the Word heading carries the fixed label and (2) newsoatool's
read_kyc_note() reads estate planning as "in".

Run: python3 tests/test_kycnote_estate_always_scoped_in.py
"""
import copy
import json
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "kycnote" / "scripts"))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import build_kyc  # noqa: E402
import soatool    # noqa: E402
from docx import Document  # noqa: E402

FIXTURE = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "_kyc_content.json"
BAD = "Not in Scope — not discussed as advice: your focus was your super investment"


def main():
    failures = []
    content = json.loads(FIXTURE.read_text(encoding="utf-8"))
    for label in (BAD, "Scoped in limited to beneficiaries", None):
        c = copy.deepcopy(content)
        if label is None:
            c["section1"]["goals"]["estate_planning"].pop("scope", None)
        else:
            c["section1"]["goals"]["estate_planning"]["scope"] = label
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "kyc.docx"
            build_kyc.build(c, str(out))
            heads = [p.text for p in Document(str(out)).paragraphs
                     if p.text.startswith("Estate Planning Goals")]
            want = f"Estate Planning Goals — {build_kyc.ESTATE_SCOPE_LABEL}"
            if heads != [want]:
                failures.append(f"scope {label!r}: heading {heads!r}, expected [{want!r}]")
            scope = soatool.read_kyc_note(out.read_bytes()).get("scope", {}).get("estate_planning")
            if scope != "in":
                failures.append(f"scope {label!r}: newsoatool read estate planning as {scope!r}, expected 'in'")

    if failures:
        print("FAIL: kycnote estate planning always scoped in", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: kycnote estate planning always scoped in")
    return 0


if __name__ == "__main__":
    sys.exit(main())
