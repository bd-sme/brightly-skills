#!/usr/bin/env python3
"""
Acceptance test for the debt-mismatch hard-refuse gate (Workstream 6b, 2026-09-02):
`newsoatool --preflight` must REFUSE (exit 2, both figures named) — not just warn —
when a paraplanner-entered manual "Other debts" figure on the Insurance Inputs
sheet disagrees with the Fact Finder's own debt-row sum. Before this workstream, a
numeric manual cell was silently ASSUMED to already include everything (including
any investment property debt), which is exactly what dropped a real client's
$540,000 investment-property loan from the whole needs calculation (the Lange
production incident, 2026-09-02).

Whitfield's own fixture now models this shape directly (case.DELIBERATE_GAPS
["manual_other_debts_excludes_investment_loan"]): the Insurance Inputs manual cell
holds $40,000 (a personal-loan-sized figure), while the Fact Finder's own debt rows
(the $410,000 investment property debt + $0 personal loans) sum to $410,000.

Run: python3 tests/test_workstream6_debt_refuse_gate.py
"""
import json
import shutil
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"


def test_whitfield_debt_mismatch_refuses(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    if not WHITFIELD.exists():
        failures.append(f"Whitfield fixture not found at {WHITFIELD} — run "
                         f"tests/fixtures/synthetic/generate_synthetic_case.py first")
        return

    # Bypass the OTHER hard-refuse gate (missing inscalc results — Whitfield is
    # deliberately left without one, see test_workstream6_preflight_gate.py) with a
    # disposable copy + dummy inscalc.json, so THIS test reaches the debt-mismatch
    # gate specifically. The manual-cell/FF-sum disagreement is untouched.
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly_dir = work_folder / "Brightly"
        brightly_dir.mkdir(exist_ok=True)
        (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        report = soatool.preflight_client(str(work_folder))

    if not report.get("refuse_reason"):
        failures.append(f"expected preflight to REFUSE on the manual-cell/FF-sum "
                         f"debt mismatch, got: {report!r}")
        return
    reason = report["refuse_reason"]
    if "$40,000" not in reason:
        failures.append(f"refuse_reason must name the manual cell's figure "
                         f"($40,000): {reason!r}")
    if "$410,000" not in reason:
        failures.append(f"refuse_reason must name the Fact Finder's debt sum "
                         f"($410,000): {reason!r}")
    if report.get("ready_to_generate") is not False:
        failures.append("ready_to_generate must be False when preflight refuses")


def test_extract_ff_inputs_never_assumes_manual_cell_is_total(failures):
    """other_debts must always be the Fact Finder's own sum — the manual cell is
    recorded separately (manual_other_debts_cell) but never substituted in."""
    sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))
    import importlib
    import extract_ff_inputs
    importlib.reload(extract_ff_inputs)

    ff_path = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    if not ff_path.exists():
        failures.append(f"Whitfield Fact Finder not found at {ff_path}")
        return

    import subprocess
    proc = subprocess.run(
        [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
         str(ff_path), "ws6b_test"],
        capture_output=True, text=True, encoding="utf-8",
    )
    import json
    import re
    m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
    if not m:
        failures.append(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:500]!r}")
        return
    data = json.loads(m.group())
    inputs = data["inputs"]
    if inputs["other_debts"] != 410000.0:
        failures.append(f"expected other_debts=410000.0 (the Fact Finder's own "
                         f"investment-property debt sum), got {inputs['other_debts']!r} "
                         f"— the manual cell must never be substituted in")
    if inputs.get("manual_other_debts_cell") != 40000.0:
        failures.append(f"expected manual_other_debts_cell=40000.0 recorded "
                         f"separately, got {inputs.get('manual_other_debts_cell')!r}")


def test_other_debts_override_bypasses_the_refuse(failures):
    """2026-09-02 (Workstream 6d/6b interaction, found while re-running the real
    Lange pipeline): the Insurance Inputs manual cell lives in the source Fact
    Finder, which this pipeline never edits — so without this, an adviser's
    other_debts override would never actually let generation proceed, defeating
    overrides.json's whole purpose (a correction that survives every re-run)."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly_dir = work_folder / "Brightly"
        brightly_dir.mkdir(exist_ok=True)
        (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        (brightly_dir / "overrides.json").write_text(json.dumps([
            {"field": "other_debts", "value": 410000, "who": "Test Adviser",
             "date": "2026-09-02", "reason": "acceptance test — reconciles the "
                                              "manual-cell/FF-sum disagreement"},
        ]), encoding="utf-8")

        report = soatool.preflight_client(str(work_folder))
        if report.get("refuse_reason"):
            failures.append(f"expected the other_debts override to bypass the "
                             f"debt-mismatch refuse, got: {report['refuse_reason']!r}")


def main():
    failures = []
    test_whitfield_debt_mismatch_refuses(failures)
    test_extract_ff_inputs_never_assumes_manual_cell_is_total(failures)
    test_other_debts_override_bypasses_the_refuse(failures)

    if failures:
        print("FAIL: Workstream 6b debt-refuse-gate acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6b debt-refuse-gate acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
