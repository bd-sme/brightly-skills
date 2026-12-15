#!/usr/bin/env python3
"""
newsoatool: ff_overrides / data_overrides (documented in SKILL.md, implemented 2026-11-16).

Before this, both config keys were silently ignored. Checks, on the synthetic Whitfield
fixture:
  1. ff_overrides change the Fact Finder cells BEFORE anything is derived: dependants
     (rows 52/55/56) give the child count, rows 8/9 the retirement age, row 73 the home value.
  2. Merge order: overrides.json "ff:r,c" / "data:Code" entries, then the config (config wins).
  3. A malformed ff_overrides entry is an error, not silently ignored.
  4. apply_data_overrides() substitutes data codes (braces optional).
  5. --preflight reads overrides.json and reports what it applied.

Run: python3 tests/test_soatool_ff_overrides.py
"""
import json
import shutil
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
import soatool  # noqa: E402

FIXTURE_DIR = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
FF = FIXTURE_DIR / "Fact_Finder_Whitfield.xlsx"


def _read(ff_overrides=None):
    data, cond = soatool.read_fact_finder(FF.read_bytes(), "High Growth", False, platform="Pearl X",
                                          ff_overrides=ff_overrides)
    return data, soatool.build_review_context(data, cond)


def test_ff_overrides_reach_derived_values(failures):
    _, base = _read()
    ovr = soatool.collect_ff_overrides([[52, 2, "Yes"], [55, 2, "Children under 18"], [56, 2, 5], [56, 4, 7],
                                        [56, 6, 8], [8, 2, 61], [9, 2, 61], [73, 2, 1234567]])
    data, facts = _read(ovr)
    if str(facts.get("child_count")) != "3":
        failures.append(f"child_count {facts.get('child_count')!r} after overriding row 56 (was {base.get('child_count')!r})")
    if str(data.get("{{RetirementAge}}")) != "61":
        failures.append(f"retirement age {data.get('{{RetirementAge}}')!r}, expected 61")
    if "1,234,567" not in str(data.get("{{ValueOfPrimaryResidence}}")):
        failures.append(f"home value {data.get('{{ValueOfPrimaryResidence}}')!r}, expected $1,234,567")
    if len(data.get("_ff_overrides_applied") or []) != 8:
        failures.append("applied overrides not recorded in _ff_overrides_applied")
    plain, _ = _read()
    if plain.get("_ff_overrides_applied"):
        failures.append("a run without overrides should record none")


def test_merge_order_config_wins(failures):
    entries = [{"field": "ff:73,2", "value": 100}, {"field": "ff:9,2", "value": 60},
               {"field": "data:ClientSalary", "value": "$1"}, {"field": "annual_gross_income", "value": 5}]
    ff = soatool.collect_ff_overrides([[73, 2, 200]], entries)
    if ff != {(73, 2): 200, (9, 2): 60}:
        failures.append(f"ff merge wrong: {ff!r}")
    dov = soatool.collect_data_overrides({"ClientSalary": "$2", "{{RetirementAge}}": "62"}, entries)
    if dov != {"{{ClientSalary}}": "$2", "{{RetirementAge}}": "62"}:
        failures.append(f"data merge wrong: {dov!r}")


def test_bad_entries_raise(failures):
    for bad in ([[73, 2]], [["73", 2, 1]], [[0, 2, 1]], [{"row": 73}]):
        try:
            soatool.collect_ff_overrides(bad)
            failures.append(f"{bad!r} should raise")
        except ValueError:
            pass
    try:
        soatool.collect_data_overrides([["ClientSalary", "x"]])
        failures.append("data_overrides as a list should raise")
    except ValueError:
        pass


def test_apply_data_overrides(failures):
    data = {"{{ClientSalary}}": "$100,000"}
    applied = soatool.apply_data_overrides(data, soatool.collect_data_overrides({"ClientSalary": "$120,000", "NewCode": None}))
    if data.get("{{ClientSalary}}") != "$120,000" or data.get("{{NewCode}}") != "":
        failures.append(f"data overrides not applied: {data!r}")
    if len(applied) != 2:
        failures.append("apply_data_overrides should report each change")


def test_preflight_reads_overrides_json(failures):
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp) / "Synthetic Client"
        shutil.copytree(FIXTURE_DIR, folder)
        (folder / "Brightly").mkdir(exist_ok=True)
        # preflight refuses an insurance-in-scope client with no inscalc results (by design)
        (folder / "Brightly" / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        (folder / "Brightly" / "overrides.json").write_text(json.dumps(
            [{"field": "ff:9,2", "value": 61, "who": "test", "date": "2026-11-16", "reason": "confirmed"}]), encoding="utf-8")
        report = soatool.preflight_client(str(folder))
        applied = (report.get("resolved") or {}).get("ff_overrides_applied") or []
        if not any(a.get("row") == 9 and a.get("col") == 2 and a.get("to") == 61 for a in applied):
            failures.append(f"preflight did not apply overrides.json ff:9,2 (resolved keys: {sorted((report.get('resolved') or {}).keys())})")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            fails += [f"{name}: {m}" for m in f]
    for m in fails:
        print("FAIL", m, file=sys.stderr)
    print("PASS: newsoatool ff_overrides / data_overrides" if not fails else f"{len(fails)} failure(s)")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
