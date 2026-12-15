#!/usr/bin/env python3
"""
Regression test (2026-10-19, Ethan Shaw / Reece Ferguson) for a BLANK
"Years of income to leave your family" answer zeroing income replacement.

In the live Fact Finder, Insurance Inputs!B8 is ='Fact Finder'!B138, which is
='Type Here'!C117 (where the client types). A blank C117 shows as 0 at both
formula layers. extract_ff_inputs.py read that 0 as an explicit answer
(defaulted=False), so populate_inscalc.py wrote 0 into the B64/B65 overrides
and replaced the v3.6 flat 5-year income replacement with $0.

The fix follows the formula chain: a blank source cell is unanswered
(defaulted -> B64/B65 left blank -> flat 5); a typed 0 stays explicit.

Run: python3 tests/test_years_income_blank_zero.py
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = REPO_ROOT / "inscalc" / "scripts"
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"


def _chain_workbook(path, answer):
    """Three-layer chain shaped like the live Fact Finder template."""
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active.title = "Type Here"
    wb.create_sheet("Fact Finder")
    wb.create_sheet("Insurance Inputs")
    wb["Type Here"]["C117"] = answer
    wb["Fact Finder"]["B138"] = "='Type Here'!C117"
    wb["Insurance Inputs"]["B8"] = "='Fact Finder'!B138"
    wb.save(path)


def test_formula_source_blank(failures):
    sys.path.insert(0, str(SCRIPTS))
    sys.path.insert(0, str(REPO_ROOT / "shared"))
    import extract_ff_inputs as m
    cases = [(None, True, "blank answer"), ("", True, "empty-string answer"),
             (0, False, "typed 0"), (5, False, "typed 5")]
    with tempfile.TemporaryDirectory() as tmp:
        for answer, want, why in cases:
            p = Path(tmp) / "chain.xlsx"
            _chain_workbook(p, answer)
            got = m._formula_source_blank(str(p), "Insurance Inputs", "B8")
            if got != want:
                failures.append(f"_formula_source_blank with {why}: got {got}, expected {want}")
        # A literal 0 typed straight into Insurance Inputs is an explicit answer.
        import openpyxl
        p = Path(tmp) / "literal.xlsx"
        _chain_workbook(p, None)
        wb = openpyxl.load_workbook(p)
        wb["Insurance Inputs"]["B8"] = 0
        wb.save(p)
        if m._formula_source_blank(str(p), "Insurance Inputs", "B8"):
            failures.append("a 0 typed on Insurance Inputs must count as explicit")


def _run_extract(ii_value):
    import openpyxl
    with tempfile.TemporaryDirectory() as tmp:
        work = Path(tmp) / "whitfield.xlsx"
        shutil.copy(WHITFIELD / "Fact_Finder_Whitfield.xlsx", work)
        wb = openpyxl.load_workbook(work)
        wb["Insurance Inputs"].cell(row=8, column=2, value=ii_value)
        wb.save(work)
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS / "extract_ff_inputs.py"), str(work), "years_income_blank_zero_test"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        )
        mm = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not mm:
            raise AssertionError(f"no JSON printed: {proc.stdout[:800]!r}\nstderr: {proc.stderr[:800]!r}")
        d = json.loads(mm.group())
        return d["inputs"].get("years_income_to_leave_family"), d["flags"].get("years_income_to_leave_family_defaulted")


def test_end_to_end(failures):
    if not WHITFIELD.exists():
        print("SKIP end-to-end: Whitfield fixture not found")
        return
    for ii_value, want in ((None, (1, True)), (0, (0, False)), (5, (5, False))):
        try:
            got = _run_extract(ii_value)
        except Exception as e:
            failures.append(f"Insurance Inputs={ii_value!r}: raised {e}")
            continue
        if (got[0], bool(got[1])) != want:
            failures.append(f"Insurance Inputs={ii_value!r}: got years={got[0]!r} defaulted={got[1]!r}, expected {want}")


def main():
    failures = []
    test_formula_source_blank(failures)
    test_end_to_end(failures)
    if failures:
        print("FAIL: years-income blank/zero tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: years-income blank/zero tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
