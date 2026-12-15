#!/usr/bin/env python3
"""
Regression test (2026-10-26): the Final check (soa-compliance-check step 10).

Paraplanning workflow: draft check on the SOA labelled Draft in the paraplanning
folder → paraplanner applies the fixes and saves it as FINAL → Final check before
upload. final_check.py must:
  - pass NOT READY for a FINAL that is just the marked-up "Draft Checked" copy saved
    as Final (banner, ⚑ QA notes, highlights, unfixed findings all left in);
  - recognise a flagged passage as fixed even when the same words still appear
    elsewhere (e.g. the table of contents) — compared against the Draft;
  - never modify the FINAL.

Run: python3 tests/test_qacheck_final_check.py
"""
import hashlib
import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = REPO_ROOT / "soa-compliance-check" / "scripts"
DRAFT = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "Brightly" / \
    "SOA_Draft_Marcus_Whitfield_20260902.docx"
FINDINGS = [
    {"search_text": "Fees, Charges, Commissions & Other Interests", "tier": "material",
     "label": "T1", "issue": "heading wording", "fix": "Reword"},
    {"search_text": "Thomas Strmecki and Banyan Securities Pty Ltd are required to disclose",
     "tier": "minor", "label": "T2", "issue": "wording", "fix": "Reword"},
]


def _run(args):
    return subprocess.run([sys.executable] + [str(a) for a in args], capture_output=True,
                          text=True, encoding="utf-8", errors="replace")


def _final_check(final, td, findings_path):
    out = Path(td) / (final.stem + ".json")
    r = _run([SCRIPTS / "final_check.py", final, "--client-folder", td, "--draft", DRAFT,
              "--draft-findings", findings_path, "--out", out])
    if r.returncode != 0:
        raise RuntimeError(r.stderr[-800:])
    return json.loads(out.read_text(encoding="utf-8"))


def _make_fixed_final(path):
    import docx
    from docx.oxml.ns import qn
    d = docx.Document(str(DRAFT))
    paras = list(d.paragraphs) + [p for t in d.tables for row in t.rows
                                  for c in row.cells for p in c.paragraphs]
    for p in paras:
        t = p.text
        if not p.runs:
            continue
        if "[FLAG:" in t:
            for r in p.runs:
                r.text = re.sub(r"\[FLAG:[^\]]*\]", "(completed)", r.text)
        if t.startswith("Thomas Strmecki and Banyan Securities Pty Ltd are required to disclose"):
            p.runs[0].text = "Your adviser and Banyan Securities Pty Ltd must disclose to you:"
            for r in p.runs[1:]:
                r.text = ""
        if t.strip() == "Fees, Charges, Commissions & Other Interests":
            p.runs[0].text = "Fees, Charges, Commissions and Other Interests"
            for r in p.runs[1:]:
                r.text = ""
    for p in list(d.paragraphs):
        if p.text.strip().startswith("⚑"):
            p._element.getparent().remove(p._element)
    for el in list(d.element.iter(qn("w:color"))):
        if (el.get(qn("w:val")) or "").upper() in ("FF0000", "C05000", "C00000"):
            el.getparent().remove(el)
    for el in list(d.element.iter(qn("w:highlight"))):
        el.getparent().remove(el)
    d.save(str(path))


def test_careless_and_fixed_finals(failures):
    with tempfile.TemporaryDirectory() as td:
        tdp = Path(td)
        (tdp / "Brightly").mkdir()
        fpath = tdp / "Brightly" / "SOA_Draft_Checked_Findings_Test_20261026.json"
        fpath.write_text(json.dumps(FINDINGS), encoding="utf-8")

        # careless FINAL = the marked-up Draft Checked copy, saved as Final
        checked = tdp / "Brightly" / "SOA_Draft_Checked_Test_20261026.docx"
        r = _run([SCRIPTS / "annotate_soa.py", DRAFT, "--findings", fpath, "--out", checked,
                  "--client", "Test"])
        if r.returncode != 0:
            failures.append("annotate_soa.py failed: " + r.stderr[-300:]); return
        careless = tdp / "SOA_Final_Test_careless.docx"
        careless.write_bytes(checked.read_bytes())
        before = hashlib.sha256(careless.read_bytes()).hexdigest()
        rep = _final_check(careless, td, fpath)
        if hashlib.sha256(careless.read_bytes()).hexdigest() != before:
            failures.append("final_check modified the FINAL")
        if rep["verdict"] != "NOT READY":
            failures.append(f"careless FINAL should be NOT READY, got {rep['verdict']}")
        checks = {b["check"] for b in rep["blockers"]}
        for need in ("artefact", "qa_highlight", "review_colour", "draft_finding_not_fixed"):
            if need not in checks:
                failures.append(f"careless FINAL: missing blocker {need!r} (got {sorted(checks)})")
        if not all("not fixed" in e["status"] for e in rep["earlier_findings"]
                   if e["source"] == "draft_findings"):
            failures.append("careless FINAL: unchanged findings not reported as not fixed")

        # properly fixed FINAL
        fixed = tdp / "SOA_Final_Test_20261026.docx"
        _make_fixed_final(fixed)
        rep = _final_check(fixed, td, fpath)
        left = {b["check"] for b in rep["blockers"]} - {"automated_B4"}   # fixture has no inscalc
        if left:
            failures.append(f"fixed FINAL still has blockers: {sorted(left)}")
        if any("not fixed" in e["status"] or "UNCHANGED" in e["status"]
               for e in rep["earlier_findings"]):
            failures.append("fixed FINAL: a changed passage was reported as not fixed "
                            "(TOC repeat of the heading must not count)")


def main():
    failures = []
    test_careless_and_fixed_finals(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
