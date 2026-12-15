#!/usr/bin/env python3
"""
Acceptance test for Workstream 6d (2026-09-02): <ClientFolder>/Brightly/overrides.json
is the one place a hand correction lives, so a re-run of the pipeline never
reverts it (the Lange incident: the same income-parsing bug and the same missing
investment-property debt were fixed once, by hand, then silently came back on the
next automated run).

Covers:
  1. shared/overrides.py: load/collapse/get round-trip.
  2. inscalc/scripts/extract_ff_inputs.py --client-folder applies an
     "annual_gross_income" override on top of Whitfield's own (correct, in this
     fixture) extraction, and records it under "overrides_applied".
  3. newsoatool preflight_client() lists active overrides in its report.

Run: python3 tests/test_workstream6_overrides.py
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
sys.path.insert(0, str(REPO_ROOT / "shared"))
from overrides import load_overrides, overrides_by_field, get_override_value  # noqa: E402


def test_shared_overrides_roundtrip(failures):
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = Path(tmp) / "client"
        brightly = client_folder / "Brightly"
        brightly.mkdir(parents=True)
        entries = [
            {"field": "annual_gross_income", "value": 300000, "who": "Thomas Strmecki",
             "date": "2026-09-01", "reason": "k-suffix misparse, corrected from FF text"},
            {"field": "other_debts", "value": 580000, "who": "Thomas Strmecki",
             "date": "2026-09-01", "reason": "includes the $540,000 investment property loan"},
        ]
        (brightly / "overrides.json").write_text(json.dumps(entries), encoding="utf-8")

        loaded = load_overrides(str(client_folder))
        if loaded != entries:
            failures.append(f"load_overrides round-trip mismatch: {loaded!r}")
        by_field = overrides_by_field(loaded)
        if get_override_value(by_field, "annual_gross_income") != 300000:
            failures.append("get_override_value did not return the overridden income")
        if get_override_value(by_field, "nonexistent_field", default="fallback") != "fallback":
            failures.append("get_override_value did not fall back for a missing field")

    # Missing file -> [] , never an exception.
    if load_overrides("/definitely/does/not/exist") != []:
        failures.append("expected [] for a missing overrides.json")
    if load_overrides(None) != []:
        failures.append("expected [] when client_folder is None")


def test_inscalc_applies_override(failures):
    if not WHITFIELD.exists():
        failures.append(f"Whitfield fixture not found at {WHITFIELD}")
        return
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly = work_folder / "Brightly"
        brightly.mkdir(exist_ok=True)
        (brightly / "overrides.json").write_text(json.dumps([
            {"field": "annual_gross_income", "value": 999999, "who": "Test Adviser",
             "date": "2026-09-02", "reason": "acceptance test override"},
        ]), encoding="utf-8")

        proc = subprocess.run(
            [sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
             str(work_folder / "Fact_Finder_Whitfield.xlsx"), "ws6d_test",
             "--client-folder", str(work_folder)],
            capture_output=True, text=True, encoding="utf-8",
        )
        import re
        m = re.search(r"\{.*\}", proc.stdout, re.DOTALL)
        if not m:
            failures.append(f"extract_ff_inputs.py did not print JSON: {proc.stdout[:500]!r}")
            return
        data = json.loads(m.group())
        if data["inputs"].get("annual_gross_income") != 999999:
            failures.append(f"expected the overridden income (999999) to win, got "
                             f"{data['inputs'].get('annual_gross_income')!r}")
        applied = data.get("overrides_applied", [])
        if not any(a["field"] == "annual_gross_income" and a["value"] == 999999
                   for a in applied):
            failures.append(f"expected overrides_applied to record the income override, "
                             f"got: {applied!r}")


def test_preflight_lists_overrides(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    if not WHITFIELD.exists():
        failures.append("Whitfield fixture not found")
        return
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly = work_folder / "Brightly"
        brightly.mkdir(exist_ok=True)
        (brightly / "overrides.json").write_text(json.dumps([
            {"field": "scenario", "value": "7", "who": "Test Adviser",
             "date": "2026-09-02", "reason": "acceptance test"},
        ]), encoding="utf-8")
        (brightly / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        ff_inputs_path = brightly / "Marcus Whitfield_ff_inputs.json"
        if ff_inputs_path.exists():
            snap = json.loads(ff_inputs_path.read_text(encoding="utf-8"))
            snap.get("inputs", {})["manual_other_debts_cell"] = None
            ff_inputs_path.write_text(json.dumps(snap), encoding="utf-8")

        report = soatool.preflight_client(str(work_folder))
        overrides = report.get("overrides")
        if not overrides or not any(o.get("field") == "scenario" for o in overrides):
            failures.append(f"expected preflight's report to list the active "
                             f"'scenario' override, got: {overrides!r}")


def main():
    failures = []
    test_shared_overrides_roundtrip(failures)
    test_inscalc_applies_override(failures)
    test_preflight_lists_overrides(failures)

    if failures:
        print("FAIL: Workstream 6d overrides.json acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6d overrides.json acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
