#!/usr/bin/env python3
"""
Acceptance test (2026-09-16) for validate_inscalc.py's V11_DOCUMENTED_TARGET
dollar-figure extraction.

Found on Graham Milne: his documented target note read "...cover matched to
the $135,000 mortgage plus extra funds..." and the gate reported the
extracted target as $135,000,000,000 (135 BILLION) -- $135,000 x 1,000,000,
because the regex's optional (k|m) suffix matched the leading letter of the
very next ordinary word ("mortgage" -> "m"). The same trap fires on equally
natural phrasing like "$50,000 kids fund" ("kids" -> "k" -> x1,000).

A genuine k/m suffix ("$135k", "$1.2m") is never immediately followed by
another letter, so the fix adds a negative lookahead requiring that.

Run: python3 tests/test_validate_inscalc_dollar_extraction.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "inscalc" / "scripts"))


def _extract_dollar_from_note(note):
    """Reproduce validate_inscalc.py's V11 check in isolation by feeding it a
    minimal results/inputs pair and reading back the parsed target via the
    rendered gate message (the extraction itself is a closure inside check(),
    not a standalone function, so we exercise it end-to-end through check())."""
    import validate_inscalc as v
    results = {
        "life": {"strategy_a_dime": {"in_scope": True, "cover_required": 0,
                                      "documented_target_note": note,
                                      "income_replacement_years_override": 0}},
        "tpd": {"strategy_a_needs": {"in_scope": True, "cover_required": 0,
                                      "documented_target_note": "",
                                      "income_replacement_years_override": 0}},
        "strategy_a": {"life_in_scope": True, "tpd_in_scope": True, "ip_in_scope": True,
                       "life_recommended": 0, "tpd_recommended": 0, "ip_monthly_gross": 0},
        "ip": {"ip_benefit_period": "To age 65"},
    }
    inputs = {"years_income_to_leave_family": 0, "retirement_age": 65, "current_age": 61}
    g = v.check(results, inputs)
    flag = next((f for f in g.flags if f["code"] == "V11_DOCUMENTED_TARGET"
                 and f["title"].startswith("Life")), None)
    return flag["detail"] if flag else None


def test_mortgage_word_not_read_as_million_suffix(failures):
    detail = _extract_dollar_from_note(
        "Client stated: cover matched to the $135,000 mortgage plus extra funds "
        "for his wife.")
    if detail is None:
        failures.append("expected a V11 flag to fire")
        return
    if "$135,000,000,000" in detail or "135 billion" in detail.lower():
        failures.append(f"the mortgage-suffix bug is back: {detail!r}")
    if "$135,000 " not in detail and "$135,000." not in detail and "$135,000)" not in detail:
        failures.append(f"expected the target to read as $135,000, got: {detail!r}")


def test_kids_word_not_read_as_thousand_suffix(failures):
    detail = _extract_dollar_from_note("Client wants $50,000 kids fund set aside.")
    if detail is None:
        failures.append("expected a V11 flag to fire")
        return
    if "$50,000,000" in detail:
        failures.append(f"the kids-suffix bug is back: {detail!r}")


def test_genuine_k_suffix_still_scales(failures):
    detail = _extract_dollar_from_note("Client wants approximately $135k for Life cover.")
    if detail is None:
        failures.append("expected a V11 flag to fire")
        return
    if "$135,000" not in detail:
        failures.append(f"expected a genuine '$135k' to still scale to $135,000, got: {detail!r}")


def test_plain_figure_in_parentheses_still_parses(failures):
    """Regression guard: the original Blake Brookfield / Emery Radley style note
    ('keep the same level of Life coverage ($301,000)') must still parse."""
    detail = _extract_dollar_from_note("keep the same level of Life coverage ($301,000)")
    if detail is None:
        failures.append("expected a V11 flag to fire")
        return
    if "$301,000" not in detail:
        failures.append(f"expected $301,000 to still parse correctly, got: {detail!r}")


def test_date_before_dollar_figure_not_misread(failures):
    """Found on David Iacobucci: his target note referenced a Certificate of
    Currency dated 16/09/2026 before the real dollar figure. The old regex's
    optional \\$? prefix let .search() latch onto the bare '2,026' in the date
    ('16/09/2026' -> '2026' -> misread as $2,026) instead of the real
    $1,718,657 figure that appears later in the note. Fixed by trying a
    mandatory-$ regex first, falling back to the permissive one only if no
    $ sign appears anywhere in the note."""
    detail = _extract_dollar_from_note(
        "Existing TAL cover per Certificate of Currency (16/09/2026, Policy "
        "1670766): Life $1,718,657, Income Protection $6,968/month.")
    if detail is None:
        failures.append("expected a V11 flag to fire")
        return
    if "$2,026" in detail:
        failures.append(f"the date-misread-as-dollar bug is back: {detail!r}")
    if "$1,718,657" not in detail:
        failures.append(f"expected the target to read as $1,718,657, got: {detail!r}")


def main():
    failures = []
    test_mortgage_word_not_read_as_million_suffix(failures)
    test_kids_word_not_read_as_thousand_suffix(failures)
    test_genuine_k_suffix_still_scales(failures)
    test_plain_figure_in_parentheses_still_parses(failures)
    test_date_before_dollar_figure_not_misread(failures)

    if failures:
        print("FAIL: validate_inscalc dollar-extraction acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: validate_inscalc dollar-extraction acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
