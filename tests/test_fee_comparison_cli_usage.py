#!/usr/bin/env python3
"""
Acceptance test for client-fee-comparison's CLI usage messages (2026-09-08) —
found while diagnosing an unusually long Blake Brookfield newsoatool run: Brightly
was seen grepping build_workbook.py's source for "def main|sys.argv|argparse"
mid-run, even though the correct invocation is already documented clearly in
SKILL.md. The likely cause: build_comparison_doc.py, build_workbook.py, and
calc_fees.py all read sys.argv positionally with no argument-count check, so a
wrong invocation raises a raw IndexError/traceback instead of a clear usage
message — every other script in this repo with a CLI either uses argparse or
prints a usage message on misuse. This doesn't fix a performance problem (a
real timed run confirmed there isn't one — the pipeline completes in well
under a minute), but it removes one plausible reason an agent would need to go
read source code mid-task to self-diagnose a wrong invocation.

Run: python3 tests/test_fee_comparison_cli_usage.py
"""
import subprocess
import sys
import tempfile
import os
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = REPO_ROOT / "client-fee-comparison" / "scripts"
FIXTURE_SCENARIO = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "_fee_scenario.json"


def _run(script, args):
    return subprocess.run([sys.executable, str(SCRIPTS / script), *args],
                           capture_output=True, text=True)


def test_build_comparison_doc_usage_message_on_wrong_args(failures):
    r = _run("build_comparison_doc.py", [])
    if r.returncode == 0:
        failures.append("expected a non-zero exit with no arguments")
    if "Usage:" not in r.stderr:
        failures.append(f"expected a clear usage message on stderr, got: {r.stderr!r}")
    if "Traceback" in r.stderr:
        failures.append("expected a clean usage message, not a raw Python traceback")


def test_build_workbook_usage_message_on_wrong_args(failures):
    r = _run("build_workbook.py", ["only_one_arg.json"])
    if r.returncode == 0:
        failures.append("expected a non-zero exit with only one argument")
    if "Usage:" not in r.stderr:
        failures.append(f"expected a clear usage message on stderr, got: {r.stderr!r}")
    if "Traceback" in r.stderr:
        failures.append("expected a clean usage message, not a raw Python traceback")


def test_calc_fees_usage_message_on_wrong_args(failures):
    r = _run("calc_fees.py", [])
    if r.returncode == 0:
        failures.append("expected a non-zero exit with no arguments")
    if "Usage:" not in r.stderr:
        failures.append(f"expected a clear usage message on stderr, got: {r.stderr!r}")
    if "Traceback" in r.stderr:
        failures.append("expected a clean usage message, not a raw Python traceback")


def test_correct_usage_still_works_for_all_three(failures):
    if not FIXTURE_SCENARIO.exists():
        failures.append("Whitfield fee scenario fixture not found")
        return
    with tempfile.TemporaryDirectory() as tmp:
        out_docx = os.path.join(tmp, "x.docx")
        out_xlsx = os.path.join(tmp, "x.xlsx")
        r1 = _run("build_comparison_doc.py", [str(FIXTURE_SCENARIO), out_docx])
        r2 = _run("build_workbook.py", [str(FIXTURE_SCENARIO), out_xlsx])
        r3 = _run("calc_fees.py", [str(FIXTURE_SCENARIO)])
        if r1.returncode != 0 or not os.path.exists(out_docx):
            failures.append(f"build_comparison_doc.py regressed with correct "
                             f"args: exit {r1.returncode}, stderr {r1.stderr!r}")
        if r2.returncode != 0 or not os.path.exists(out_xlsx):
            failures.append(f"build_workbook.py regressed with correct args: "
                             f"exit {r2.returncode}, stderr {r2.stderr!r}")
        if r3.returncode != 0:
            failures.append(f"calc_fees.py regressed with correct args: "
                             f"exit {r3.returncode}, stderr {r3.stderr!r}")


def main():
    failures = []
    test_build_comparison_doc_usage_message_on_wrong_args(failures)
    test_build_workbook_usage_message_on_wrong_args(failures)
    test_calc_fees_usage_message_on_wrong_args(failures)
    test_correct_usage_still_works_for_all_three(failures)

    if failures:
        print("FAIL: fee-comparison CLI usage acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: fee-comparison CLI usage acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
