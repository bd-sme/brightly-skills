#!/usr/bin/env python3
"""
Acceptance test for the preflight inscalc gate (2026-09-01): `newsoatool
--preflight` must refuse (exit 2, with a named reason) when insurance is in
scope for the client but no inscalc results JSON (`*_inscalc.json`) exists in
the client folder — catching a skipped inscalc run at the preflight step
(step 3 of the pipeline) rather than letting it surface much later as
soa-compliance-check's B4 "cannot verify sums insured" FLAG.

Covers:
  1. Whitfield as-is (insurance in scope, deliberately no inscalc JSON — see
     tests/fixtures/synthetic/README.md's documented gap): preflight refuses,
     exit code 2, with `refuse_reason` in both the JSON report and stderr.
  2. The same folder, copied, with a `*_inscalc.json` file added: preflight
     proceeds normally (exit 0, no `refuse_reason`).

Run: python3 tests/test_workstream6_preflight_gate.py
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
SOATOOL = REPO_ROOT / "newsoatool" / "soatool.py"
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"


def _run_preflight(client_folder):
    proc = subprocess.run(
        [sys.executable, str(SOATOOL), "--preflight", str(client_folder)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    return proc


def test_refuses_without_inscalc_json(failures):
    if not WHITFIELD.exists():
        failures.append(f"Whitfield fixture not found at {WHITFIELD} — run "
                         f"tests/fixtures/synthetic/generate_synthetic_case.py first")
        return
    existing = list(WHITFIELD.glob("**/*_inscalc.json"))
    if existing:
        failures.append(f"test fixture assumption broken: Whitfield already has an "
                         f"inscalc JSON ({existing!r}) — this test needs the documented "
                         f"deliberate gap (no inscalc run) to be genuinely absent")
        return

    proc = _run_preflight(WHITFIELD)
    if proc.returncode != 2:
        failures.append(f"expected exit code 2 (refused) when no inscalc JSON exists, "
                         f"got {proc.returncode}. stderr: {proc.stderr[:500]!r}")
    if "REFUSED:" not in proc.stderr:
        failures.append(f"expected a named REFUSED reason on stderr, got: "
                         f"{proc.stderr[:500]!r}")
    try:
        report = json.loads(proc.stdout)
    except json.JSONDecodeError:
        failures.append(f"preflight's stdout was not valid JSON: {proc.stdout[:500]!r}")
        return
    if not report.get("refuse_reason"):
        failures.append(f"expected 'refuse_reason' in the JSON report, got: {report!r}")
    if report.get("ready_to_generate") is not False:
        failures.append("ready_to_generate must be False when preflight refuses")


def test_proceeds_with_inscalc_json(failures):
    if not WHITFIELD.exists():
        failures.append("Whitfield fixture not found")
        return

    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly_dir = work_folder / "Brightly"
        brightly_dir.mkdir(exist_ok=True)
        (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        # Neutralise the OTHER hard-refuse gate (Workstream 6b) — Whitfield's own
        # fixture deliberately models a manual Other-debts cell that disagrees with
        # the Fact Finder's own debt sum (see test_workstream6_debt_refuse_gate.py);
        # this test is only about the inscalc-missing gate.
        ff_inputs_path = brightly_dir / "Marcus Whitfield_ff_inputs.json"
        if ff_inputs_path.exists():
            snapshot = json.loads(ff_inputs_path.read_text(encoding="utf-8"))
            snapshot.get("inputs", {})["manual_other_debts_cell"] = None
            ff_inputs_path.write_text(json.dumps(snapshot), encoding="utf-8")

        proc = _run_preflight(work_folder)
        if proc.returncode == 2:
            failures.append(f"expected preflight to proceed once an inscalc JSON exists, "
                             f"but it still refused. stderr: {proc.stderr[:500]!r}")
            return
        if proc.returncode != 0:
            failures.append(f"expected exit code 0 with the inscalc JSON present, got "
                             f"{proc.returncode}. stderr: {proc.stderr[:800]!r}")
        try:
            report = json.loads(proc.stdout)
        except json.JSONDecodeError:
            failures.append(f"preflight's stdout was not valid JSON: {proc.stdout[:500]!r}")
            return
        if report.get("refuse_reason"):
            failures.append(f"did not expect a refuse_reason once the inscalc JSON "
                             f"exists: {report['refuse_reason']!r}")


def main():
    failures = []
    test_refuses_without_inscalc_json(failures)
    test_proceeds_with_inscalc_json(failures)

    if failures:
        print("FAIL: preflight inscalc gate acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: preflight inscalc gate acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
