#!/usr/bin/env python3
"""
Regression test (2026-09-23, Matthew Kerrigan) for a ff_inputs.json auto-discovery
gap in extract_results.py.

extract_results.py tries to locate the companion "<client_slug>_ff_inputs.json"
file to populate results["inputs"] (used by validate_inscalc.py's input-dependent
checks -- V2/V3/V5/etc). Its search only ever looked in the hardcoded
/tmp/inscalc_temp scratch directory, never in the calculator file's own
directory. Running extract_results.py a second time directly against a
calculator already landed in a client's Brightly/ folder (not the scratch dir)
-- a legitimate, common thing to do when re-deriving results without redoing
the whole pipeline -- silently found nothing, leaving results["inputs"] == {}.

This didn't corrupt the actual needs-analysis figures (those come from the
calculator's own recalculated cells, independent of the inputs block), but it
silently no-op'd validate_inscalc.py's dependant-aware checks. For a real
client (Matthew Kerrigan, three dependent children on file) this produced a
false-positive V3_CHILD_COST_NO_CHILD ("no dependent child on file").

Fixed by also searching the calculator's own directory, using the same
candidate-name patterns and the "exactly one loose match" fallback.

Run: python3 tests/test_extract_results_ff_inputs_discovery.py
"""
import subprocess
import sys
import json
import shutil
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
CALC_FIXTURE = WHITFIELD / "Insurance Needs Calculator - Marcus Whitfield.xlsx"
FF_INPUTS_FIXTURE = WHITFIELD / "_ff_inputs.json"


def _run_extract_results_from_own_dir(work_dir):
    """Copy the calculator and its slug-named ff_inputs.json into the SAME
    directory (simulating a calculator run a second time from its final,
    landed Brightly/ folder location, well away from /tmp/inscalc_temp), then
    run extract_results.py with no explicit 3rd argument.

    Uses a deliberately distinctive client-name slug so this can never
    coincidentally match a stray leftover file in the real, shared
    /tmp/inscalc_temp scratch directory -- the whole point of this test is to
    prove the calc_dir-based discovery works on its own, not to accidentally
    piggyback on the pre-existing temp_dir candidates.
    """
    calc_copy = work_dir / "Insurance Needs Calculator - Zzregtest Uniqueclient.xlsx"
    shutil.copy(CALC_FIXTURE, calc_copy)
    ff_inputs_copy = work_dir / "Zzregtest_Uniqueclient_ff_inputs.json"
    shutil.copy(FF_INPUTS_FIXTURE, ff_inputs_copy)

    out_path = work_dir / "results.json"
    proc = subprocess.run(
        [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_results.py"),
         str(calc_copy), str(out_path), "--allow-appendix-a"],
        capture_output=True, text=True, encoding="utf-8",
    )
    if not out_path.exists():
        raise AssertionError(f"extract_results.py did not write an output file.\n"
                              f"stdout: {proc.stdout[:800]!r}\nstderr: {proc.stderr[:800]!r}")
    with open(out_path, encoding="utf-8") as f:
        return json.load(f), proc.stderr


def test_ff_inputs_found_next_to_calculator(failures):
    if not CALC_FIXTURE.exists() or not FF_INPUTS_FIXTURE.exists():
        failures.append("Whitfield calculator/ff_inputs fixtures not found — skipping")
        return
    with tempfile.TemporaryDirectory() as tmp:
        try:
            results, stderr = _run_extract_results_from_own_dir(Path(tmp))
        except Exception as e:
            failures.append(f"extract_results.py raised: {e}")
            return

    inputs = results.get("inputs", {})
    if not inputs:
        failures.append("expected results['inputs'] to be populated from the companion "
                         "ff_inputs.json sitting next to the calculator, got {} (empty) -- "
                         f"stderr: {stderr[:400]!r}")
    elif inputs.get("current_age") != 41:
        failures.append(f"expected inputs['current_age'] == 41 from the fixture, got: "
                         f"{inputs.get('current_age')!r}")


def main():
    failures = []
    test_ff_inputs_found_next_to_calculator(failures)

    if failures:
        print("FAIL: extract_results ff_inputs discovery acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: extract_results ff_inputs discovery acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
