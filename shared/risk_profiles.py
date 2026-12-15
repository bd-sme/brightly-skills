#!/usr/bin/env python3
"""
The canonical Brightday risk-profile tier names — ONE list, shared by every
skill that needs to recognise or validate a risk-profile term, so they can
never drift apart again.

2026-09-02 (Workstream 6i, item 2): before this, soa-compliance-check's C5
check carried its own hardcoded `_RISK_PROFILE_TERMS` list that simply never
got "High Conviction" added to it when newsoatool started using that term —
so a draft correctly stating "assessed as High Conviction" still FLAGged as
"no risk-profile statement found". Two independent hardcoded lists in two
skills is exactly how that kind of drift happens; this module is the fix.

Sourced from newsoatool's own risk-profile registry (PROFILE_GROWTH_BAND in
soatool.py, which maps each tier to its typical growth-asset band) plus the
Pearl allocation workbook's own sheet names (newsoatool/Asset Allocation
Tables Risk Profile vs Recommended.xlsx — "SAA High Conviction", "DAA High
Growth", etc. name every tier this firm actually uses). When a new tier is
added to either of those, add it here too — do not hardcode a duplicate list
anywhere else.
"""

# Longest-first isn't required for exact-match lookups (see soa-compliance-
# check's _matched_term, which compares a whole captured phrase, not a
# substring), but keeping it longest-first is cheap insurance for any other
# caller that DOES do substring/prefix matching.
RISK_PROFILE_TERMS = [
    "Moderately Conservative",
    "High Conviction",
    "High Growth",
    "Conservative",
    "Balanced",
    "Moderate",
    "Growth",
]


def performance_fee_profile(risk_profile, model=""):
    """(profile to name on the Pearl performance fee insert, key of the benchmark index) for a client.

    Pearl benchmarks every model against the S&P Blended Equity and Bond index for its risk profile
    (the Investment Policy Statements, v5.00): Moderate is measured against the Balanced index and the
    High Conviction models against the High Growth index, so a High Conviction client reads as High Growth.
    A profile Pearl has no benchmark for ("Moderately Conservative", blank, anything else) returns
    (the profile as given, None) so the caller can ask the adviser rather than guess.
    """
    rp = (risk_profile or "").strip()
    both = f"{rp} {model or ''}".lower()
    if "conviction" in both or "high growth" in both:
        return "High Growth", "High Growth"
    low = (rp or (model or "")).strip().lower()
    if "moderately conservative" in low:
        return rp, None
    for name, key in (("conservative", "Conservative"), ("moderate", "Balanced"), ("balanced", "Balanced"), ("growth", "Growth")):
        if name in low:
            return ("Moderate" if name == "moderate" else key), key
    return rp, None
