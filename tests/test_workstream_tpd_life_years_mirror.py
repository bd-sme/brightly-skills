#!/usr/bin/env python3
"""
Acceptance test (2026-09-15) for the TPD/Life income-replacement-years defect
found while running Harper Hartley: with no dependants, Life's income-
replacement-years override is always derived from `years_income_to_leave_family`
(existing field), but TPD had no equivalent default -- it silently fell back to
the calculator's raw Years-to-Retirement multiplier. For Harper (29, 38 years to
retirement, $121,000 income) this produced a Strategy A TPD figure of
$5,076,224 against a Life figure of $886,224 for the same "no dependants" fact
-- the same over-insurance defect class the 2026-09-14 v3.1 DIME fix addressed
for Life (Casey Carrow, Devon Dunmore), just not yet guarded for TPD.

Two-part fix:
  1. extract_ff_inputs.py now defaults `tpd_income_replacement_years` to match
     `years_income_to_leave_family` whenever the paraplanner hasn't set an
     explicit, different override for TPD specifically.
  2. validate_inscalc.py gains V13_TPD_LIFE_YEARS_MISMATCH as a belt-and-braces
     gate check: CONFIRM whenever TPD's override is missing while Life's is set,
     or the two disagree -- catches the defect even if a results JSON was
     produced some other way (a hand-edited override, an older client folder,
     a future code path that bypasses extract_ff_inputs.py).

Run: python3 tests/test_workstream_tpd_life_years_mirror.py
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))
import validate_inscalc as v  # noqa: E402


def _run_extract(work_folder, overrides=None):
    brightly = work_folder / "Brightly"
    brightly.mkdir(exist_ok=True)
    if overrides is not None:
        (brightly / "overrides.json").write_text(json.dumps(overrides), encoding="utf-8")

    proc = subprocess.run(
        [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
         str(work_folder / "Fact_Finder_Whitfield.xlsx"), "tpd_mirror_test",
         "--client-folder", str(work_folder)],
        capture_output=True, text=True, encoding="utf-8",
    )
    import re
    m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
    if not m:
        raise AssertionError(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:500]!r}")
    return json.loads(m.group())


def test_tpd_defaults_to_life_when_no_override(failures):
    if not WHITFIELD.exists():
        failures.append(f"Whitfield fixture not found at {WHITFIELD}")
        return
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        # No overrides.json at all -- the common case for a brand-new client.
        data = _run_extract(work_folder, overrides=[])

        life_years = data["inputs"].get("years_income_to_leave_family")
        tpd_years = data["inputs"].get("tpd_income_replacement_years")
        if tpd_years != life_years:
            failures.append(f"expected tpd_income_replacement_years ({tpd_years!r}) to "
                             f"default to years_income_to_leave_family ({life_years!r})")
        if data["flags"].get("tpd_income_replacement_years_defaulted_from_life") is not True:
            failures.append("expected tpd_income_replacement_years_defaulted_from_life=True "
                             "when no explicit TPD override was given")


def test_explicit_tpd_override_still_wins(failures):
    if not WHITFIELD.exists():
        failures.append(f"Whitfield fixture not found at {WHITFIELD}")
        return
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        data = _run_extract(work_folder, overrides=[
            {"field": "tpd_income_replacement_years", "value": 5, "who": "Test Adviser",
             "date": "2026-09-15", "reason": "deliberately different from Life for this test"},
        ])

        if data["inputs"].get("tpd_income_replacement_years") != 5:
            failures.append(f"expected the explicit TPD override (5) to win, got "
                             f"{data['inputs'].get('tpd_income_replacement_years')!r}")
        if data["flags"].get("tpd_income_replacement_years_defaulted_from_life") is not False:
            failures.append("expected tpd_income_replacement_years_defaulted_from_life=False "
                             "when an explicit TPD override was supplied")
        applied_fields = {a["field"] for a in data.get("overrides_applied", [])}
        if "tpd_income_replacement_years" not in applied_fields:
            failures.append("expected tpd_income_replacement_years in overrides_applied")


def test_gate_flags_the_original_bug_shape(failures):
    """Reproduces the exact real-world shape found on Harper Hartley: Life's
    override is set (0, no dependants), TPD's is missing entirely -- as would
    happen with a results JSON produced before this fix, or a hand-edited one."""
    results = {
        "life": {"strategy_a_dime": {"in_scope": True, "income_replacement_years_override": 0.0}},
        "tpd": {"strategy_a_needs": {"in_scope": True, "income_replacement_years_override": None}},
        "strategy_a": {"life_in_scope": True, "tpd_in_scope": True, "ip_in_scope": True,
                       "life_recommended": 886224, "tpd_recommended": 5076224,
                       "ip_monthly_gross": 7058},
        "ip": {"ip_benefit_period": "To age 65"},
    }
    inputs = {"years_income_to_leave_family": 0, "retirement_age": 67, "current_age": 29}
    g = v.check(results, inputs)
    found = any(f["code"] == "V13_TPD_LIFE_YEARS_MISMATCH" for f in g.flags)
    if not found:
        failures.append(f"expected V13_TPD_LIFE_YEARS_MISMATCH to fire for the "
                         f"Life-set/TPD-blank shape, got flags: {g.flags!r}")


def test_gate_flags_a_genuine_mismatch(failures):
    """Life and TPD both set, but to different values -- still worth a CONFIRM
    (may be deliberate, but must be seen, not silently accepted)."""
    results = {
        "life": {"strategy_a_dime": {"in_scope": True, "income_replacement_years_override": 0.0}},
        "tpd": {"strategy_a_needs": {"in_scope": True, "income_replacement_years_override": 5.0}},
        "strategy_a": {"life_in_scope": True, "tpd_in_scope": True, "ip_in_scope": True,
                       "life_recommended": 886224, "tpd_recommended": 700000,
                       "ip_monthly_gross": 7058},
        "ip": {"ip_benefit_period": "To age 65"},
    }
    inputs = {"years_income_to_leave_family": 0, "retirement_age": 67, "current_age": 29}
    g = v.check(results, inputs)
    found = any(f["code"] == "V13_TPD_LIFE_YEARS_MISMATCH" for f in g.flags)
    if not found:
        failures.append(f"expected V13_TPD_LIFE_YEARS_MISMATCH to fire when Life=0 "
                         f"and TPD=5 disagree, got flags: {g.flags!r}")


def test_gate_stays_quiet_when_matched(failures):
    """The fixed shape (both zeroed, matching) must NOT fire V13 -- this is
    Harper Hartley's actual corrected data."""
    results = {
        "life": {"strategy_a_dime": {"in_scope": True, "income_replacement_years_override": 0.0}},
        "tpd": {"strategy_a_needs": {"in_scope": True, "income_replacement_years_override": 0.0}},
        "strategy_a": {"life_in_scope": True, "tpd_in_scope": True, "ip_in_scope": True,
                       "life_recommended": 886224, "tpd_recommended": 478224,
                       "ip_monthly_gross": 7058},
        "ip": {"ip_benefit_period": "To age 65"},
    }
    inputs = {"years_income_to_leave_family": 0, "retirement_age": 67, "current_age": 29}
    g = v.check(results, inputs)
    found = any(f["code"] == "V13_TPD_LIFE_YEARS_MISMATCH" for f in g.flags)
    if found:
        failures.append("expected V13_TPD_LIFE_YEARS_MISMATCH to stay quiet when "
                         "Life and TPD income-replacement-years already match")


def test_gate_skips_out_of_scope_covers(failures):
    """A declined TPD/Life has no live recommendation to protect -- V13 must not
    false-fire just because the (irrelevant) override fields differ."""
    results = {
        "life": {"strategy_a_dime": {"in_scope": True, "income_replacement_years_override": 0.0}},
        "tpd": {"strategy_a_needs": {"in_scope": False, "income_replacement_years_override": None}},
        "strategy_a": {"life_in_scope": True, "tpd_in_scope": False, "ip_in_scope": True,
                       "life_recommended": 886224, "tpd_recommended": 0,
                       "ip_monthly_gross": 7058},
        "ip": {"ip_benefit_period": "To age 65"},
    }
    inputs = {"years_income_to_leave_family": 0, "retirement_age": 67, "current_age": 29}
    g = v.check(results, inputs)
    found = any(f["code"] == "V13_TPD_LIFE_YEARS_MISMATCH" for f in g.flags)
    if found:
        failures.append("expected V13_TPD_LIFE_YEARS_MISMATCH to skip an out-of-scope TPD")


def main():
    failures = []
    test_tpd_defaults_to_life_when_no_override(failures)
    test_explicit_tpd_override_still_wins(failures)
    test_gate_flags_the_original_bug_shape(failures)
    test_gate_flags_a_genuine_mismatch(failures)
    test_gate_stays_quiet_when_matched(failures)
    test_gate_skips_out_of_scope_covers(failures)

    if failures:
        print("FAIL: TPD/Life income-replacement-years mirror acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: TPD/Life income-replacement-years mirror acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
