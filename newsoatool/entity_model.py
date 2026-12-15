#!/usr/bin/env python3
"""
entity_model.py — shared data shapes for newsoatool's preflight and (from Workstream 4)
template-fill: a canonical, structured representation of a client's super funds,
insurers and policies, plus the "flag" shape preflight uses to surface anything
ambiguous or conflicting for the paraplanner/adviser to resolve.

Design rule (explicit, from the SOA-agent engineering brief): super_fund, insurer,
policy_owner and premium_funding_method are always SEPARATE fields. Never concatenate
a fund name and an insurer name into one display string, even when a client holds
cover in both places — they are different entities with different implications
(group cover inside a fund is replaced on rollover; a standalone policy outside super
is not, unless explicitly rolled).
"""

# ── Flags ─────────────────────────────────────────────────────────────────────
# A stable shape for anything preflight found ambiguous, conflicting, or worth an
# adviser's explicit confirmation — designed so a later template-fill step can render
# these directly as adviser flags in the draft (e.g. an amber highlighted note) without
# re-deriving the underlying logic. `source_values` records every candidate value found
# and where it came from; `chosen_value` is what generation will actually use (None if
# generation cannot proceed without a human choosing).

SEVERITY_BLOCK = "block"  # generation should not proceed until resolved
SEVERITY_WARN  = "warn"   # generation can proceed; the adviser must see this in the draft
SEVERITY_INFO  = "info"   # informational only; no adviser action required


def make_flag(flag_id, severity, message, source_values=None, chosen_value=None):
    """Build one flag in the stable shape template-fill (Workstream 4) will consume.

    flag_id        short stable slug, e.g. "liquid_savings_conflict", "dependant_count_mismatch"
    severity       one of SEVERITY_BLOCK / SEVERITY_WARN / SEVERITY_INFO
    message        human-readable, paraplanner-facing explanation
    source_values  dict of {source_name: value} — every candidate found and where from
    chosen_value   the value generation will actually use, or None if undecided
    """
    if severity not in (SEVERITY_BLOCK, SEVERITY_WARN, SEVERITY_INFO):
        raise ValueError(f"invalid flag severity: {severity!r}")
    return {
        "id": flag_id,
        "severity": severity,
        "message": message,
        "source_values": dict(source_values or {}),
        "chosen_value": chosen_value,
    }


# ── Entities ──────────────────────────────────────────────────────────────────
# A "cover item" belongs to exactly one of two places: INSIDE a super fund (group
# cover — cover_type differentiates it from the fund's investment side) or held by a
# STANDALONE insurer as its own policy. The two are never merged into one list without
# their container, because the advice implications differ (a fund's group cover is
# normally replaced on rollover; a standalone policy is not, unless the client
# explicitly says to roll the premium funding).

COVER_TYPES = ("life", "tpd", "ip", "trauma")


def make_cover_item(cover_type, sum_insured, *, premium=None, structure="group",
                     underwriting=None):
    """One cover item held INSIDE a super fund (structure='group' by default — the
    normal case for fund-held insurance; 'underwritten' if the fund confirms otherwise)."""
    if cover_type not in COVER_TYPES:
        raise ValueError(f"invalid cover_type: {cover_type!r}")
    return {
        "cover_type": cover_type,
        "sum_insured": sum_insured,
        "premium": premium,
        "structure": structure,
        "underwriting": underwriting,
    }


# 2026-09-02 (Workstream 6e): the real-world Fact Finder shape that produced the
# "Mercer Super Trust, TAL Insurance" bug (the Lange incident) — an insurer's name
# entered into an extra fund-name slot, because that's the only multi-column table
# on the Insurance Inputs/Fact Finder sheet a paraplanner has to record a second
# policy's cover figures in. A fund-name cell matching this list is a standalone
# insurer, never a second super fund, regardless of what balance/other data sits
# alongside it. Extend this list as new insurers turn up in real Fact Finders.
KNOWN_INSURERS = (
    "TAL", "Zurich", "NEOS", "AIA", "MLC", "OnePath", "MetLife", "ClearView",
    "Resolution Life",
)


def is_known_insurer(name):
    """True if `name` (a fund-name-slot value) matches a known standalone insurer,
    case-insensitively, as a whole word (so "TAL" matches "TAL Insurance" but not
    e.g. "Metropolitan Life", which merely contains "MetLife"'s substring)."""
    import re
    if not name:
        return False
    n = str(name).strip()
    for insurer in KNOWN_INSURERS:
        if re.search(rf"\b{re.escape(insurer)}\b", n, re.IGNORECASE):
            return True
    return False


def make_super_fund(name, *, balance=None, investment_option=None, fund_type=None,
                     cover=None):
    """A super fund entity. `cover` is a list of make_cover_item(...) dicts held
    inside this fund — never an insurer name, even when the group cover is
    underwritten by a named insurer behind the scenes; that underwriter detail (if
    known) belongs on the individual cover item, not this fund's identity fields."""
    return {
        "kind": "super_fund",
        "name": name,
        "balance": balance,
        "investment_option": investment_option,
        "fund_type": fund_type,
        "cover": list(cover or []),
    }


def make_policy(insurer, policy_number, cover_type, sum_insured, *, premium=None,
                 policy_owner=None, premium_funding_method=None, commenced=None):
    """One policy held by a STANDALONE insurer, entirely separate from any super fund.

    insurer                 the insurer's name — never combined with a fund name
    policy_owner             who legally owns the policy ("Personal" / "Superannuation" /
                             a named entity) — derived from premium_funding_method when
                             not stated explicitly, but always kept as its own field
    premium_funding_method  verbatim funding description (e.g. "Personal (non-super)",
                             "Rollover-funded from prior super consolidation") — the
                             source of truth; policy_owner is a classification of it,
                             not a replacement for it
    """
    if cover_type not in COVER_TYPES:
        raise ValueError(f"invalid cover_type: {cover_type!r}")
    return {
        "kind": "policy",
        "insurer": insurer,
        "policy_number": policy_number,
        "cover_type": cover_type,
        "sum_insured": sum_insured,
        "premium": premium,
        "policy_owner": policy_owner or classify_policy_owner(premium_funding_method),
        "premium_funding_method": premium_funding_method,
        "commenced": commenced,
    }


def classify_policy_owner(premium_funding_method):
    """Best-effort classification of policy_owner FROM premium_funding_method, kept
    as a separate derived field rather than folded into funding_method itself, so a
    template can show "Owner: Personal" and "Funding: Rollover-funded from prior
    super consolidation" as two distinct, individually-editable facts."""
    t = (premium_funding_method or "").lower()
    # Check the "non-super"/"non super" negation FIRST — "Personal (non-super)" contains
    # the substring "super", so a naive "super" in t check misclassifies it.
    if "non-super" in t or "non super" in t or "personal" in t:
        return "Personal"
    if "rollover" in t or "superannuation" in t or "super" in t:
        return "Superannuation"
    return "Unknown — confirm with adviser"


def policies_from_cover_summary(insurer, raw_policies):
    """Turn read_existing_cover_summary()'s raw per-policy dicts into make_policy(...)
    entries — one per cover type actually present (a "Life + TPD (linked)" policy
    becomes two entries, sharing policy_number/funding/commenced, since make_policy()
    deliberately keeps one cover_type per entry, matching make_cover_item()'s shape
    for a fund's group cover)."""
    out = []
    for rp in raw_policies:
        for cover_type, sum_insured in (("life", rp.get("life_sum_insured", 0)),
                                         ("tpd", rp.get("tpd_sum_insured", 0))):
            if not sum_insured:
                continue
            out.append(make_policy(
                insurer, rp.get("policy_number", ""), cover_type, sum_insured,
                premium=rp.get("annual_premium"),
                premium_funding_method=rp.get("funding"),
                commenced=rp.get("commenced"),
            ))
    return out


def build_entity_model(super_funds, standalone_policies):
    """Assemble the final entity model. super_funds: list of make_super_fund(...).
    standalone_policies: list of make_policy(...). Kept as two separate top-level
    lists (never merged) — a template iterates them independently, since a fund's
    group cover and a standalone insurer's policy render in different sections of
    the SOA with different disclosure obligations."""
    return {
        "super_funds": list(super_funds or []),
        "standalone_policies": list(standalone_policies or []),
    }
