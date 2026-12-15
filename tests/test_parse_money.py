#!/usr/bin/env python3
"""
Unit tests for shared/parse_money.py — the single canonical dollar/income parser
(2026-09-02, replacing every ad-hoc parser in kycnote/inscalc/preflight/newsoatool).

This is the fix for the Lange production incident: a composite income string
("$195k Base Salary + 120k Bonus ($300k total)") was previously summed WITHOUT
a "k" magnitude multiplier, parsing as $495 instead of $300,000, which fed a
$29/month IP recommendation instead of ~$17,500/month.

Run: python3 tests/test_parse_money.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))
from parse_money import parse_money  # noqa: E402


def _check(failures, text, expected_value, **expected_meta):
    r = parse_money(text)
    if r["value"] != expected_value:
        failures.append(f"parse_money({text!r}): expected value {expected_value!r}, "
                         f"got {r['value']!r} (full result: {r!r})")
        return
    for k, v in expected_meta.items():
        if r.get(k) != v:
            failures.append(f"parse_money({text!r}): expected {k}={v!r}, got "
                             f"{r.get(k)!r} (full result: {r!r})")


def test_the_lange_bug_case(failures):
    # The actual production incident: an explicit "$300k total" must win outright.
    _check(failures, "$195k Base Salary + 120k Bonus  ($300k total ) Super is paid also on bonuses ",
           300000.0, source="explicit_total", is_composite=True)


def test_range_component_sum(failures):
    # No explicit total -> sum components; a range contributes its low end and
    # sets is_range.
    _check(failures, "$195,000 base plus $120,000 to $150,000 bonus",
           315000.0, is_composite=True, is_range=True)


def test_plain_composite_sum(failures):
    # No total, no range -> plain sum of every money token (the Whitfield fixture
    # case — must keep working exactly as before).
    _check(failures, "$185,000 base + $65,000 annual bonus", 250000.0,
           is_composite=True, is_range=False, source="component_sum")


def test_bare_number(failures):
    _check(failures, "495000", 495000.0, is_composite=False, source="single_value")
    _check(failures, 40000, 40000.0, source="single_value")


def test_single_dollar_figure_with_k_suffix(failures):
    _check(failures, "$300k", 300000.0, is_composite=False, source="single_value")
    _check(failures, "$1.5m", 1500000.0, is_composite=False)


def test_frequency_detected_not_converted(failures):
    r = parse_money("$7,500 per month")
    if r["value"] != 7500.0:
        failures.append(f"expected value 7500.0 unconverted, got {r['value']!r}")
    if r["frequency"] != "monthly":
        failures.append(f"expected frequency 'monthly', got {r['frequency']!r}")

    r2 = parse_money("$90,000 p.a.")
    if r2["value"] != 90000.0:
        failures.append(f"expected value 90000.0, got {r2['value']!r}")
    if r2["frequency"] != "annual":
        failures.append(f"expected frequency 'annual', got {r2['frequency']!r}")


def test_empty_and_none(failures):
    r = parse_money(None)
    if r["value"] is not None:
        failures.append(f"expected None for empty input, got {r!r}")
    r2 = parse_money("")
    if r2["value"] is not None:
        failures.append(f"expected None for blank string, got {r2!r}")
    r3 = parse_money("Yes")
    if r3["value"] is not None:
        failures.append(f"expected None for a non-numeric word like 'Yes', got {r3!r}")


def main():
    failures = []
    test_the_lange_bug_case(failures)
    test_range_component_sum(failures)
    test_plain_composite_sum(failures)
    test_bare_number(failures)
    test_single_dollar_figure_with_k_suffix(failures)
    test_frequency_detected_not_converted(failures)
    test_empty_and_none(failures)

    if failures:
        print("FAIL: parse_money acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: parse_money acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
