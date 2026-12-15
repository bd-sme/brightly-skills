#!/usr/bin/env python3
"""
Acceptance tests for Workstream 3 (entity model), pointed at the synthetic
"Whitfield" case. Regenerate the fixture first if these fail unexpectedly:

    python3 tests/fixtures/synthetic/generate_synthetic_case.py

Covers:
  1. inscalc/scripts/extract_ff_inputs.py --client-folder lands an inputs
     snapshot into <client_folder>/Brightly/, independent of whether later
     recalculation/extraction succeeds.
  2. newsoatool preflight_client() reconciles the Fact Finder's investment
     property loan ($410,000) against that landed snapshot end-to-end —
     verified, not just surfaced — case.DELIBERATE_GAPS["missing_investment_loan"].
  3. Dependant-count mismatch (FF: 1 child, calculator: 2) is FLAGged in the
     stable flag shape — case.DELIBERATE_GAPS["dependant_count_mismatch"].
  4. The entity model: group cover lives ON the super fund entity (structure
     'group'); the two standalone TAL policies are separate entities with
     policy_owner correctly classified from premium_funding_method, and
     super_fund/insurer names are never concatenated —
     case.DELIBERATE_GAPS["fund_insurer_similarity_trap"].
  5. Every flag (liquid_savings_conflict, dependant_count_mismatch) has the
     stable shape WS4 needs: id, severity, source_values, chosen_value, message.

Run: python3 tests/test_workstream3_entity_model.py
"""
import json
import shutil
import sys
import tempfile
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
FF_INPUTS_SNAPSHOT = WHITFIELD / "Brightly" / "Marcus Whitfield_ff_inputs.json"


@pytest.fixture(scope="module")
def report():
    """newsoatool preflight_client() output for a disposable Whitfield copy that
    carries an inscalc results json — built once for all four entity-model checks,
    mirroring main()'s single preflight run below. The `report` fixture name is
    local to this module (unlike the shared `failures` fixture in conftest.py)."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    with tempfile.TemporaryDirectory() as tmp:
        return soatool.preflight_client(str(_whitfield_copy_with_inscalc(tmp)))


def _whitfield_copy_with_inscalc(dest_parent):
    """A temp copy of Whitfield with a dummy inscalc RESULTS json added (distinct
    from the ff_inputs snapshot checked above) — this test exercises
    preflight_client()'s debt/dependant/entity-model logic, unrelated to the
    2026-09-01 "no inscalc results -> refuse" gate (see
    test_workstream6_preflight_gate.py). The real Whitfield fixture is
    deliberately left without an inscalc results json (case.py's needs
    calculator is intentionally stale — soa-compliance-check's B4 test relies
    on that gap), so this test works on a disposable copy instead.

    Also neutralises the debt-mismatch hard-refuse gate (Workstream 6b) —
    Whitfield's fixture deliberately models a manual Insurance Inputs "Other
    debts" cell that disagrees with the Fact Finder's own debt sum (see
    test_workstream6_debt_refuse_gate.py), which isn't this test's concern."""
    work_folder = Path(dest_parent) / "whitfield"
    shutil.copytree(WHITFIELD, work_folder)
    brightly_dir = work_folder / "Brightly"
    brightly_dir.mkdir(exist_ok=True)
    (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
        json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
    ff_inputs_path = brightly_dir / "Marcus Whitfield_ff_inputs.json"
    if ff_inputs_path.exists():
        snapshot = json.loads(ff_inputs_path.read_text(encoding="utf-8"))
        snapshot.get("inputs", {})["manual_other_debts_cell"] = None
        ff_inputs_path.write_text(json.dumps(snapshot), encoding="utf-8")
    return work_folder


def test_snapshot_landed_in_client_folder(failures):
    if not FF_INPUTS_SNAPSHOT.exists():
        failures.append(f"expected inscalc's inputs snapshot at {FF_INPUTS_SNAPSHOT} — "
                         f"did build_needs_calculator.py run extract_ff_inputs.py with --client-folder?")
        return
    snap = json.loads(FF_INPUTS_SNAPSHOT.read_text(encoding="utf-8"))
    if snap.get("inputs", {}).get("investment_property_debt") != 410000.0:
        failures.append(f"landed snapshot missing investment_property_debt=410000.0: {snap.get('inputs')!r}")


def _flag(report, flag_id):
    return next((f for f in report.get("flags", []) if f.get("id") == flag_id), None)


def test_debt_verified_end_to_end(failures, report):
    # No debt_mismatch / investment_property_debt_unverified flag should fire — the FF's
    # $410,000 investment property loan and inscalc's landed other_debts must agree exactly,
    # proving the figure was VERIFIED against the calculator's actual inputs, not merely
    # surfaced from the Fact Finder on its own (which is all Workstream 2 could do before
    # the snapshot was landed in the client folder).
    if _flag(report, "debt_mismatch") is not None:
        failures.append(f"unexpected debt_mismatch flag: {_flag(report, 'debt_mismatch')!r}")
    if _flag(report, "investment_property_debt_unverified") is not None:
        failures.append("investment_property_debt_unverified fired — the snapshot should have "
                         "let preflight verify the loan automatically instead of falling back "
                         "to manual-confirmation mode")
    debts = report["resolved"].get("debts_on_record", {})
    if debts.get("Investment property loan") != "$410,000":
        failures.append(f"debts_on_record missing/wrong investment property loan: {debts!r}")


def test_dependant_mismatch_flag(failures, report):
    flag = _flag(report, "dependant_count_mismatch")
    if flag is None:
        failures.append("expected a dependant_count_mismatch flag (FF: 1 child, calculator: 2)")
        return
    for key in ("id", "severity", "message", "source_values", "chosen_value"):
        if key not in flag:
            failures.append(f"dependant_count_mismatch flag missing key {key!r}: {flag!r}")
    if flag.get("source_values", {}).get("fact_finder_child_count") != 1:
        failures.append(f"expected fact_finder_child_count=1: {flag.get('source_values')!r}")
    if flag.get("source_values", {}).get("needs_calculator_child_ages") != [11, 8]:
        failures.append(f"expected needs_calculator_child_ages=[11, 8]: {flag.get('source_values')!r}")


def test_liquid_savings_flag_shape(failures, report):
    flag = _flag(report, "liquid_savings_conflict")
    if flag is None:
        failures.append("expected a liquid_savings_conflict flag")
        return
    for key in ("id", "severity", "message", "source_values", "chosen_value"):
        if key not in flag:
            failures.append(f"liquid_savings_conflict flag missing key {key!r}: {flag!r}")
    if flag.get("chosen_value") != 65000.0:
        failures.append(f"expected chosen_value=65000.0 (the SME override): {flag.get('chosen_value')!r}")


def test_entity_model(failures, report):
    entities = report["resolved"].get("entities")
    if entities is None:
        failures.append("expected resolved.entities to be present")
        return

    funds = entities.get("super_funds", [])
    if len(funds) != 1 or funds[0].get("name") != "Mercer Super Trust":
        failures.append(f"expected exactly one super fund 'Mercer Super Trust': {funds!r}")
        return
    fund_cover_types = {c["cover_type"] for c in funds[0].get("cover", [])}
    if fund_cover_types != {"life", "tpd"}:
        failures.append(f"expected the fund's group cover to be {{'life','tpd'}}: {fund_cover_types!r}")
    if any(c.get("structure") != "group" for c in funds[0].get("cover", [])):
        failures.append(f"expected every fund cover item to be structure='group': {funds[0].get('cover')!r}")

    policies = entities.get("standalone_policies", [])
    if len(policies) != 4:  # 2 policies x (life + tpd) each
        failures.append(f"expected 4 standalone policy entries (2 policies x life+tpd): got {len(policies)}: {policies!r}")

    insurers = {p["insurer"] for p in policies}
    if insurers != {"TAL"}:
        failures.append(f"expected every standalone policy's insurer to be 'TAL': {insurers!r}")

    # The core entity-model rule: super_fund and insurer are never the same field or
    # concatenated into one string anywhere in the model.
    for p in policies:
        if funds[0]["name"] in (p.get("insurer") or "") or p.get("insurer") in (funds[0]["name"] or ""):
            failures.append(f"fund name and insurer name appear conflated in a policy entity: {p!r}")

    by_number = {}
    for p in policies:
        by_number.setdefault(p["policy_number"], []).append(p)

    personal_policy = by_number.get("TAL-PN-774213", [])
    if not personal_policy or any(p.get("policy_owner") != "Personal" for p in personal_policy):
        failures.append(f"expected TAL-PN-774213 (funding 'Personal (non-super)') to classify "
                         f"policy_owner='Personal': {personal_policy!r}")
    if not personal_policy or any(p.get("premium_funding_method") != "Personal (non-super)" for p in personal_policy):
        failures.append(f"premium_funding_method not preserved verbatim for TAL-PN-774213: {personal_policy!r}")

    rollover_policy = by_number.get("TAL-PN-891026", [])
    if not rollover_policy or any(p.get("policy_owner") != "Superannuation" for p in rollover_policy):
        failures.append(f"expected TAL-PN-891026 (funding 'Rollover-funded from prior super "
                         f"consolidation') to classify policy_owner='Superannuation': {rollover_policy!r}")


def main():
    if not FF_INPUTS_SNAPSHOT.parent.exists():
        print(f"FAIL: fixtures not found under {WHITFIELD} — run "
              f"tests/fixtures/synthetic/generate_synthetic_case.py first.", file=sys.stderr)
        return 1

    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    with tempfile.TemporaryDirectory() as tmp:
        report = soatool.preflight_client(str(_whitfield_copy_with_inscalc(tmp)))

    failures = []
    test_snapshot_landed_in_client_folder(failures)
    test_debt_verified_end_to_end(failures, report)
    test_dependant_mismatch_flag(failures, report)
    test_liquid_savings_flag_shape(failures, report)
    test_entity_model(failures, report)

    if failures:
        print("FAIL: Workstream 3 acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 3 (entity model) acceptance tests, all 5 checks")
    return 0


if __name__ == "__main__":
    sys.exit(main())
