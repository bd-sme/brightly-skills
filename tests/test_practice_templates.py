#!/usr/bin/env python3
"""Practice templates (shared/practices.json, newsoatool/practices/<practice>/).

The Prosperum SOA and ROA templates are built from the Brightday masters by
newsoatool/tools/build_practice_templates.py. These checks fail when a master changes and the practice
templates were not rebuilt, or when Brightday's details leak into another practice's documents.

Run: python3 tests/test_practice_templates.py
"""
import io
import json
import os
import re
import sys
import tempfile
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(REPO_ROOT / "shared"), str(REPO_ROOT / "newsoatool"), str(REPO_ROOT / "newsoatool" / "tools")]
import practice as P  # noqa: E402
import build_practice_templates as B  # noqa: E402

CODE = re.compile(r"\{\{(\w+)\}\}")
NEW_CODES = {"AdviserName", "AdviserARN", "AdviserEmail"}


def codes(path):
    z = zipfile.ZipFile(path)
    found = set()
    for n in z.namelist():
        if n.startswith("word/") and n.endswith(".xml"):
            found |= set(CODE.findall(re.sub(r"<[^>]+>", "", z.read(n).decode("utf-8", "ignore"))))
    return found


def test_lookup(failures):
    if P.key(None) != "brightday" or P.key("Prosperum Wealth") != "prosperum":
        failures.append("practice.key: default should be brightday and 'Prosperum Wealth' should map to prosperum")
    for kind in ("soa", "roa"):
        if not os.path.exists(P.template("prosperum", kind)):
            failures.append(f"prosperum {kind} template missing: run newsoatool/tools/build_practice_templates.py")
    if P.template("prosperum", "ofa") is not None:
        failures.append("prosperum has no OFA template of its own; the Brightday OFA must not be used for it")
    if P.adviser("prosperum", "scott brouwer").get("arn") != "283906":
        failures.append("adviser lookup should be case-insensitive and return Scott Brouwer's ARN")


def test_templates_match_masters(failures):
    for kind in ("soa", "roa"):
        master, prac = codes(P.template("brightday", kind)), codes(P.template("prosperum", kind))
        if master - prac:
            failures.append(f"{kind}: codes/markers in the master but not the Prosperum template "
                            f"(rebuild it): {sorted(master - prac)[:10]}")
        if prac - master - NEW_CODES:
            failures.append(f"{kind}: unexpected codes in the Prosperum template: {sorted(prac - master - NEW_CODES)}")
        left = B.check(P.template("prosperum", kind))
        if left:
            failures.append(f"{kind}: Brightday details in the Prosperum template: {left}")


def test_recolour(failures):
    xml = '<w:shd w:fill="1D2951"/><w:color w:val="960145"/><w:color w:val="000000"/>'
    out = P.recolour_xml(xml, P.load("prosperum")["recolour"])
    if 'w:fill="003366"' not in out or 'w:val="005491"' not in out or 'w:val="000000"' not in out:
        failures.append(f"recolour_xml mapped wrongly: {out}")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("word/document.xml", xml)
    if P.recolour_bytes(buf.getvalue(), "brightday") != buf.getvalue():
        failures.append("recolour_bytes must leave Brightday documents unchanged")


def test_roa_fill_prosperum(failures):
    import roa_fill
    inputs = json.load(open(REPO_ROOT / "newsoatool" / "roa_inputs.example.json", encoding="utf-8"))
    for k in ("CARNumber", "PracticePhone", "PracticeAddress", "PracticeEmail", "PracticeABN", "AdviserARN"):
        inputs.pop(k, None)
    inputs.update(practice="prosperum", AdviserName="Scott Brouwer", pearl=True)
    doc, _ = roa_fill.build(inputs)
    text = "\n".join(p.text for p in doc.paragraphs)
    tables = " ".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
    for want in ("Prosperum Wealth Pty Ltd", "413758", "283906", "03 9595 3855"):
        if want not in text + tables:
            failures.append(f"Prosperum ROA is missing {want!r}")
    if "common ownership" in text + tables:
        failures.append("Prosperum ROA must not claim common ownership with Pearl (not confirmed)")
    if B.BRIGHTDAY_TERMS.search(text + tables):
        failures.append(f"Brightday details in a Prosperum ROA: {B.BRIGHTDAY_TERMS.findall(text + tables)}")


def main():
    failures = []
    test_lookup(failures)
    test_templates_match_masters(failures)
    test_recolour(failures)
    test_roa_fill_prosperum(failures)
    if failures:
        print("FAIL: practice templates", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: practice templates")
    return 0


if __name__ == "__main__":
    sys.exit(main())
