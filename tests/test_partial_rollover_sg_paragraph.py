#!/usr/bin/env python3
"""
Regression guard: a partial-rollover SOA must say where SG contributions go.

A partial rollover keeps $10,000 in the old fund so its insurance stays in place. The
SOA must then carry the "Contributions and your retained … account" paragraph: SG (and
salary sacrifice) keep going to the retained fund. A real SOA (2026-11-04) went out
without it: it was built from an outdated template and kept only the old "Opt-In" line.

Checks:
  1. qacheck E3 FLAGs the real failing shape (partial rollover + opt-in line only).
  2. E3 PASSes the standard block, and the SG-to-DASH variant.
  3. Generic insurance boilerplate about employer contributions doesn't count as
     stating where SG goes.
  4. E3 SKIPs a full rollover.
  5. The master template still carries the block inside the partial-rollover region.

Run: python3 tests/test_partial_rollover_sg_paragraph.py
"""
import re
import sys
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "soa-compliance-check" / "scripts"))
import automated_checks as ac  # noqa: E402
from docx import Document  # noqa: E402

PARTIAL = ("We recommend that you complete a partial rollover of your existing superannuation "
           "balances totalling approximately $106,495.89, currently held with AMP Super Fund, "
           "into a newly created account on the DASH Super Simplifier platform.")
OLD_OPT_IN = ("We recommend speaking to your AMP Super Fund and confirm you would like to "
              "“Opt-In” to your insurance policy to ensure they do not cancel your insurance "
              "due to no contributions being made into the account.")
BOILERPLATE = ["Premiums can be paid from pre-tax employer contributions (including salary "
               "sacrifice), effectively funded at a concessional tax rate of 15%.",
               "Up to 70% of your employer super contributions may also be covered."]
SG_RETAINED = ("We recommend you keep $10,000 in your AMP Super Fund account to keep your existing "
               "insurance in place. Your employer should continue to pay your superannuation "
               "guarantee contributions into this account.")
SG_DASH = ("Your employer superannuation guarantee contributions will be paid into your DASH "
           "account; you will need to give your employer a superannuation choice form nominating "
           "your DASH account.")


def _doc(*paras):
    d = Document()
    for p in paras:
        d.add_paragraph(p)
    return d


def _status(*paras):
    return ac.check_e3(_doc(*paras))[0]["status"]


def main():
    failures = []
    cases = [
        ("real failing SOA (opt-in line only)", (PARTIAL, OLD_OPT_IN, *BOILERPLATE), "FLAG"),
        ("standard block, SG to retained fund", (PARTIAL, "Contributions and your retained AMP Super Fund account", SG_RETAINED), "PASS"),
        ("SG to DASH variant", (PARTIAL, SG_DASH), "PASS"),
        ("full rollover", ("We recommend that you complete a full rollover and consolidation.", *BOILERPLATE), "SKIP"),
    ]
    for name, paras, want in cases:
        got = _status(*paras)
        if got != want:
            failures.append(f"{name}: E3 {got}, expected {want}")

    tpl = zipfile.ZipFile(REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx").read("word/document.xml").decode("utf8")
    text = re.sub(r"<[^>]+>", "", tpl)
    region = text[text.find("{{DeleteIfFullRollover}}"):text.find("{{EndDeleteIfFullRollover}}")]
    if "Contributions and your retained" not in region or "Your employer should continue" not in region:
        failures.append("Master_SOA_Template.docx: the partial-rollover region no longer carries the "
                        "'Contributions and your retained … account' SG paragraph")

    src = (REPO_ROOT / "newsoatool" / "soatool.py").read_text(encoding="utf-8")
    if "Partial rollover, but the SOA has no 'Contributions and your retained" not in src:
        failures.append("newsoatool end-of-run partial-rollover SG flag was removed")

    if failures:
        print("FAIL: partial rollover SG paragraph guard", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: partial rollover SG paragraph guard")
    return 0


if __name__ == "__main__":
    sys.exit(main())
