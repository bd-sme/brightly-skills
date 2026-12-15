#!/usr/bin/env python3
"""
Acceptance test for Workstream 6f (2026-09-02): decisions that must be adviser
inputs, never inferred.

  1. Recommended insurer: a quote comparing several insurers with no
     "recommended" marker in the document must never silently pick row 1 (the
     real Lange bug — Zurich, the cheapest of three, was taken over TAL, the
     adviser's actual choice). It must resolve via an in-document marker if one
     exists, else an overrides.json "recommended_insurer" entry, else FLAG.
  2. Scenario suggestion: an entity model holding any standalone underwritten
     policy must never suggest scenario 1 ("no existing underwritten cover") —
     it should suggest 7 (amend/review), matching Lange's real KYC.

Run: python3 tests/test_workstream6_recommended_insurer.py
"""
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
FIXTURES = REPO_ROOT / "tests" / "fixtures" / "synthetic"
sys.path.insert(0, str(FIXTURES))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))


def test_ambiguous_three_insurer_quote_flags(failures):
    import build_omnilife_quote
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "three_insurer_quote.docx"
        build_omnilife_quote.build_three_insurer_no_marker(path)
        with open(path, "rb") as f:
            quote_bytes = f.read()

        # 2026-11-12 owner decision: no marker and no override → the CHEAPEST insurer (by
        # premium after rebate), flagged — no longer "ambiguous, stop" (an agent once filled
        # that gap itself by picking an insurer on feature score).
        result = soatool.read_omnilife_quote(quote_bytes)
        if result.get("_recommended_insurer_ambiguous"):
            failures.append("a 3-insurer quote with distinct premiums should default to the "
                            "cheapest, not stop as ambiguous")
            return
        candidates = result.get("_recommended_insurer_candidates", [])
        if len(candidates) != 3:
            failures.append(f"expected 3 candidate insurers, got: {candidates!r}")
        if "Zurich" not in (result.get("{{RecommendedInsurer}}") or ""):
            failures.append(f"expected the cheapest (Zurich) by default, got: "
                            f"{result.get('{{RecommendedInsurer}}')!r}")
        if not result.get("_recommended_insurer_defaulted_cheapest"):
            failures.append("the cheapest-by-default choice must be flagged for the paraplanner")
        if result.get("_recommended_not_cheapest"):
            failures.append("the cheapest insurer must not be marked 'not cheapest'")


def test_override_resolves_ambiguous_quote(failures):
    import build_omnilife_quote
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "three_insurer_quote.docx"
        build_omnilife_quote.build_three_insurer_no_marker(path)
        with open(path, "rb") as f:
            quote_bytes = f.read()

        result = soatool.read_omnilife_quote(quote_bytes, recommended_override="TAL")
        if result.get("_recommended_insurer_ambiguous"):
            failures.append(f"expected the 'TAL' override to resolve the ambiguity, "
                             f"got: {result!r}")
            return
        if "TAL" not in (result.get("{{RecommendedInsurer}}") or ""):
            failures.append(f"expected {{RecommendedInsurer}} to be TAL Accelerated "
                             f"Protection (the override), got: "
                             f"{result.get('{{RecommendedInsurer}}')!r}")
        # The cheapest (Zurich, row 1) must NOT have been silently picked instead.
        if "Zurich" in (result.get("{{RecommendedInsurer}}") or ""):
            failures.append("resolved to Zurich (row 1 / cheapest) instead of the "
                             "override — this is exactly the bug being fixed")
        # TAL is dearer than Zurich → the "is cheaper than…" paragraph must get flagged.
        nc = result.get("_recommended_not_cheapest") or {}
        if "TAL" not in nc.get("recommended", "") or "Zurich" not in nc.get("cheapest", ""):
            failures.append(f"a dearer adviser choice must be marked not-cheapest: {nc!r}")


def test_single_insurer_quote_still_unambiguous(failures):
    """Whitfield's own (unchanged) quote has exactly one insurer — nothing to
    choose between, so no override is needed and no ambiguity flag fires."""
    import soatool

    whitfield_quote = FIXTURES / "whitfield" / "Insurance Summary - Marcus Whitfield.docx"
    if not whitfield_quote.exists():
        failures.append(f"Whitfield's insurance quote not found at {whitfield_quote}")
        return
    with open(whitfield_quote, "rb") as f:
        result = soatool.read_omnilife_quote(f.read())
    if result.get("_recommended_insurer_ambiguous"):
        failures.append("a single-insurer quote must never be flagged ambiguous")
    if not result.get("{{RecommendedInsurer}}"):
        failures.append("expected {{RecommendedInsurer}} to resolve for a single-insurer quote")


def test_scenario_suggestion_never_picks_one_with_underwritten_policy(failures):
    import soatool

    facts = {"has_current_super_insurance": "Yes", "has_underwritten_insurance": "No"}
    # Narrative alone (no entity-model signal, and no "underwritten"+"existing"
    # combination in the text) — old behaviour, still valid when there's genuinely
    # no standalone policy.
    sug, why = soatool._suggest_scenario(
        "Life and TPD: client has group cover only and wants to apply for new cover.",
        facts, has_standalone_underwritten_policy=False)
    if sug != "1":
        failures.append(f"sanity check failed: expected '1' with no standalone policy "
                         f"signal, got {sug!r} ({why!r})")

    # The Lange shape: narrative says "review of existing TAL cover", entity model
    # DOES hold a standalone underwritten policy — must never suggest 1.
    sug2, why2 = soatool._suggest_scenario(
        "Life and TPD: review of existing TAL cover — Tom flagged possible overinsurance.",
        facts, has_standalone_underwritten_policy=True)
    if sug2 == "1":
        failures.append(f"must never suggest scenario 1 when a standalone underwritten "
                         f"policy exists — got {sug2!r} ({why2!r})")
    if sug2 != "7":
        failures.append(f"expected scenario 7 (amend/review) for this shape, got "
                         f"{sug2!r} ({why2!r})")


def main():
    failures = []
    test_ambiguous_three_insurer_quote_flags(failures)
    test_override_resolves_ambiguous_quote(failures)
    test_single_insurer_quote_still_unambiguous(failures)
    test_scenario_suggestion_never_picks_one_with_underwritten_policy(failures)

    if failures:
        print("FAIL: Workstream 6f recommended-insurer/scenario acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6f recommended-insurer/scenario acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
