#!/usr/bin/env python3
"""
Acceptance tests for Workstream 4c's feature-bank changes (2026-09-01):
  1. A whole missing product renders every row as a hard [FLAG: ...] marker,
     not the soft "Not stated — confirm against PDS" default.
  2. A member-direct fund reads "Not applicable (member-direct fund)" on
     Adviser Tools rows, on whichever side is flagged.
  3. Whitfield's real case (Mercer Super Trust vs DASH Super Simplifier) is
     already fully banked — no flags, normal rendering — proving the bank
     lookup itself still works for the common, already-banked case.

Run: python3 tests/test_workstream4c_feature_bank.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
FEE_SCRIPTS_DIR = REPO_ROOT / "client-fee-comparison" / "scripts"
sys.path.insert(0, str(FEE_SCRIPTS_DIR))

import features_layout as fl  # noqa: E402


def test_whitfield_case_fully_banked(failures):
    bank = fl.load_bank()
    scenario = {"columns": [
        {"accounts": [{"product": "mercer_super_trust"}]},
        {"accounts": [{"product": "dash_super_simplifier"}]},
    ]}
    model = fl.build_features_model(scenario, bank)
    if model is None:
        failures.append("expected a features model for the Whitfield current/recommended pair")
        return
    if model.get("flag_message"):
        failures.append(f"did not expect a flag_message — both products are banked: {model['flag_message']!r}")
    for section in model["sections"]:
        for row in section["rows"]:
            if row["current"].startswith("[FLAG:") or row["recommended"].startswith("[FLAG:"):
                failures.append(f"unexpected hard flag on an already-banked pair: {row!r}")


def test_unbanked_product_hard_flags(failures):
    bank = fl.load_bank()
    scenario = {"columns": [
        {"accounts": [{"product": "totally_unbanked_product_xyz"}]},
        {"accounts": [{"product": "dash_super_simplifier"}]},
    ]}
    model = fl.build_features_model(scenario, bank)
    if model is None:
        failures.append("expected a features model even for an unbanked current product")
        return
    if not model.get("flag_message"):
        failures.append("expected a flag_message when the current product is unbanked")
    all_current = [row["current"] for section in model["sections"] for row in section["rows"]]
    if not all_current or not all(c.startswith("[FLAG:") for c in all_current):
        failures.append(f"expected every current-side cell to be a hard [FLAG:], got: {all_current[:3]!r}")
    if any(c == fl.NOT_STATED for c in all_current):
        failures.append("found the soft 'Not stated' default where a hard [FLAG:] was expected "
                         "(whole product missing, not a single row)")


def test_member_direct_adviser_tools(failures):
    bank = fl.load_bank()
    scenario = {
        "columns": [
            {"accounts": [{"product": "mercer_super_trust"}]},
            {"accounts": [{"product": "dash_super_simplifier"}]},
        ],
        "features": {"current_member_direct": True},
    }
    model = fl.build_features_model(scenario, bank)
    if model is None:
        failures.append("expected a features model for the member-direct scenario")
        return
    adviser_section = next((s for s in model["sections"] if s["category"] == fl.ADVISER_TOOLS_CATEGORY), None)
    if not adviser_section or not adviser_section["rows"]:
        failures.append("expected an Adviser Tools section with rows")
        return
    wrong = [r for r in adviser_section["rows"] if r["current"] != fl.NOT_APPLICABLE_MEMBER_DIRECT]
    if wrong:
        failures.append(f"expected every current-side Adviser Tools row to read "
                         f"{fl.NOT_APPLICABLE_MEMBER_DIRECT!r}, found: {wrong[:3]!r}")
    # The recommended side (DASH, not member-direct) should be unaffected.
    if any(r["recommended"] == fl.NOT_APPLICABLE_MEMBER_DIRECT for r in adviser_section["rows"]):
        failures.append("recommended side (not member-direct) incorrectly marked 'Not applicable'")


def test_features_resolve_independently_of_fee_bank(failures):
    """2026-09-01: Mercer Super Trust is banked in platform_features.json but has
    NO entry at all in platform_fees.json (the real production gap this fixes —
    see docs/feature_bank_mercer_current.md). A scenario using `custom_fees`
    (so the fee side never touches platform_fees.json) with no `product` key
    matching any features-bank key must still resolve its features column from
    the bank, by matching the column's own fund name/label directly — the
    fee-side key is a secondary fallback, never the only path."""
    bank = fl.load_bank()
    if "mercer_super_trust" not in bank.get("platforms", {}):
        failures.append("test fixture assumption broken: mercer_super_trust is no "
                         "longer in the features bank")
        return
    scenario = {"columns": [
        {"label": "Current — Mercer Super Trust", "accounts": [
            {"custom_fees": {"admin_tiers": [{"up_to": None, "rate": 0.001}]}, "balance": 100000},
        ]},
        {"accounts": [{"product": "dash_super_simplifier"}]},
    ]}
    model = fl.build_features_model(scenario, bank)
    if model is None:
        failures.append("expected a features model — Mercer is banked, resolvable by name")
        return
    if model.get("flag_message"):
        failures.append(f"did not expect a flag_message — Mercer's features ARE banked, "
                         f"just its fee entry is missing: {model['flag_message']!r}")
    all_current = [row["current"] for section in model["sections"] for row in section["rows"]]
    if not all_current:
        failures.append("expected current-side rows from the Mercer features bank entry")
    flagged = [c for c in all_current if c.startswith("[FLAG:")]
    if flagged:
        failures.append(f"Mercer's banked features rendered as unresolved flags instead of "
                         f"the bank's own values: {flagged[:3]!r}")
    # A specific banked value, to prove it's really the bank's data, not a coincidence.
    fund_structure_row = next(
        (r for section in model["sections"] for r in section["rows"]
         if r["feature"] == "Fund Structure"), None)
    expected_structure = "Master trust, CSD employer plan; pooled unit-priced options"
    if fund_structure_row is None or fund_structure_row["current"] != expected_structure:
        failures.append(f"expected 'Fund Structure' current value {expected_structure!r} "
                         f"from the Mercer bank entry, got: {fund_structure_row!r}")


def test_direct_key_resolver_is_independent_of_fee_bank(failures):
    """find_features_key/find_key_by_name must resolve against WHATEVER bank dict
    it's given — proving the same matcher genuinely serves two independent banks,
    not one hidden dependency on platform_fees.json's shape."""
    import calc_fees as cf
    fake_features_bank = {"acme_super": {"name": "Acme Super Fund", "type": "super"}}
    key = fl.find_features_key("Acme Super", fake_features_bank)
    if key != "acme_super":
        failures.append(f"expected find_features_key to resolve 'Acme Super' against a "
                         f"features-shaped bank independent of platform_fees.json, got: {key!r}")
    # And the reverse: a name only in platform_fees.json's shape must not accidentally
    # resolve against an unrelated bank that doesn't have it.
    products = cf.load_products()
    if "totally_unbanked_product_xyz" in products:
        failures.append("test fixture assumption broken")
    miss = fl.find_features_key("totally_unbanked_product_xyz", fake_features_bank)
    if miss is not None:
        failures.append(f"expected no match for a name absent from the given bank, got: {miss!r}")


def main():
    failures = []
    test_whitfield_case_fully_banked(failures)
    test_unbanked_product_hard_flags(failures)
    test_member_direct_adviser_tools(failures)
    test_features_resolve_independently_of_fee_bank(failures)
    test_direct_key_resolver_is_independent_of_fee_bank(failures)

    if failures:
        print("FAIL: Workstream 4c feature-bank tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 4c feature-bank tests (hard-flag + member-direct)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
