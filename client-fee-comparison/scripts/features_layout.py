#!/usr/bin/env python3
"""Shared model for the Features & Benefits comparison (current vs recommended).

Reads both sides from the platform features bank (data/platform_features.json).
Its keys usually match platform_fees.json's product keys by convention, but
resolution against each bank is independent (2026-09-01, see
`_resolve_platform_key`/`find_features_key`) — a fund banked in one file and
not the other still populates from whichever bank actually has it, matched by
name/alias directly rather than only by reusing the fee engine's resolved key.
A scenario `features` block can override labels or supply values for a platform
not yet in the bank (e.g. one just fetched from a PDS).

Both the Word and Excel builders render from this so they stay identical.
"""
from pathlib import Path
import json
import re
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
from calc_fees import is_accumulation, find_key_by_name

BANK_FILE = Path(__file__).resolve().parent.parent / "data" / "platform_features.json"
NOT_STATED = "Not stated — confirm against PDS"
NOT_APPLICABLE_MEMBER_DIRECT = "Not applicable (member-direct fund)"
ADVISER_TOOLS_CATEGORY = "Adviser Tools"

# 2026-09-01: a product with NO banked entry at all used to render every cell as the
# soft NOT_STATED default — indistinguishable from "this platform is banked but one
# row wasn't found in its PDS". That's no longer acceptable: a whole missing product
# is a hard gap (fetch it, or flag it — never a quiet template default), while a
# single missing row on an otherwise-banked platform stays NOT_STATED (a narrower,
# genuinely softer signal). See build_features_model()'s cur_unbanked/rec_unbanked.
def _unbanked_flag(fund_id):
    return (f"[FLAG: {fund_id} features unavailable — not in the features bank and no "
            f"PDS fetch has been recorded for it. Fetch its PDS/product guide, extract "
            f"the taxonomy rows, and bank it (manage_features_bank.py set-platform) — "
            f"never guess a value.]")


def load_bank():
    return json.loads(BANK_FILE.read_text(encoding="utf-8")) if BANK_FILE.exists() else {}


def find_features_key(name, platforms, cutoff=0.72):
    """`find_key_by_name` against `platform_features.json`'s `platforms` bank —
    resolves the FEATURES-side key only, independently of any fee-side lookup.
    2026-09-01: previously the features comparison reused whichever key the fee
    engine had already resolved (`account["product"]`) as its ONLY source — so a
    fund with no `platform_fees.json` entry at all (Mercer Super Trust was the
    production case) could never reach its own, separately-banked
    `platform_features.json` entry, even though that entry existed and was
    correctly keyed. The two banks are keyed the same way by convention, not by
    a hard dependency — this resolves a name against the features bank directly,
    on its own terms."""
    return find_key_by_name(name, platforms, cutoff)


def _account_name_hint(column, acct):
    """A free-text fund name to try against the features bank directly — the
    account's own `name` (set for a `custom_fees` account, see calc_fees.py) if
    present, else the fund name parsed out of the column label (e.g.
    "Current — Mercer Super Trust" -> "Mercer Super Trust")."""
    if acct.get("name"):
        return acct["name"]
    label = (column.get("label") or "").strip()
    m = re.match(r"^(?:current|proposed|recommended)\s*[—-]\s*(.+)$", label, re.IGNORECASE)
    return m.group(1).strip() if m else (label or None)


def _resolve_platform_key(column, platforms):
    """The features-bank key for this column's fund. Prefers the first
    Accumulation account (the one actually fee-compared) so an excluded
    Defined Benefit/Insurance Only account listed first doesn't hijack the
    features comparison; falls back to the first account if none qualify.

    Resolution order (2026-09-01 — see `find_features_key`):
      1. A direct name/alias match against the FEATURES bank itself — the
         primary path, independent of any fee-side lookup.
      2. The fee-side `product` key, but ONLY reused if it happens to also be
         a real features-bank key — a secondary fallback, not the only path.
    A fund can legitimately be banked in one file and not the other; each
    lookup is independent so a gap in one never hides data that exists in
    the other."""
    accts = column.get("accounts") or [{}]
    acct = None
    for a in accts:
        if is_accumulation(a):
            acct = a
            break
    if acct is None:
        acct = accts[0]

    name_hint = _account_name_hint(column, acct)
    if name_hint:
        direct = find_features_key(name_hint, platforms)
        if direct:
            return direct

    fee_key = acct.get("product")
    if fee_key and fee_key in platforms:
        return fee_key
    return fee_key


UNVERIFIED_SRC = "⚠ supplied inline — not independently verified against a PDS/ProductRex"


def _resolve(feats, override, feat, default_src):
    """Return (value, source) for a feature from an override dict then the bank.

    An override value MUST carry its own explicit "source" to be treated as cited —
    a bare value (or a dict with no "source") never silently inherits the platform's
    overall PDS citation (`default_src`), which is only correct for data that actually
    came from that document. Without this, a value someone typed in on the spot (a
    guess, a memory of "most funds do X") would render with the SAME citation as a
    genuinely fetched PDS fact, and a reviewer would have no way to tell them apart.
    Bank values (the `feats` table) DO get `default_src` — that citation is earned by
    the fetch-and-bank workflow in SKILL.md, which records a real source per platform.
    """
    if feat in override:
        v = override[feat]
        if isinstance(v, dict) and v.get("source"):
            return v.get("value"), v["source"]
        val = v.get("value") if isinstance(v, dict) else v
        return val, UNVERIFIED_SRC
    if feat in feats:
        v = feats[feat]
        if isinstance(v, dict):
            return v.get("value"), v.get("source", default_src)
        return v, default_src
    return None, ""


def build_features_model(scenario, bank=None):
    """Return a render-ready structure, or None if there's no current-side data
    to compare (in which case the skill should fetch + bank the current platform
    first, per SKILL.md)."""
    bank = bank if bank is not None else load_bank()
    taxonomy = bank.get("taxonomy", [])
    platforms = bank.get("platforms", {})
    cols = scenario.get("columns", [])
    if not taxonomy or len(cols) < 2:
        return None

    cur_key = _resolve_platform_key(cols[0], platforms)
    rec_key = _resolve_platform_key(cols[-1], platforms)
    cur_p = platforms.get(cur_key, {})
    rec_p = platforms.get(rec_key, {})

    override = scenario.get("features") or {}
    ov_cur = override.get("current", {})
    ov_rec = override.get("recommended", {})

    # If the current fund has no banked or overridden data at all, still RENDER the
    # section — with every current-side cell as "Not stated" (already styled grey/
    # italic by the builders) — rather than silently dropping the whole comparison.
    # A missing section is invisible; the team has no reason to notice it's gone. A
    # visibly incomplete one, flagged, tells them exactly what to go and fetch.
    cur_unbanked = not cur_p.get("features") and not ov_cur
    rec_unbanked = not rec_p.get("features") and not ov_rec

    cur_feats, rec_feats = cur_p.get("features", {}), rec_p.get("features", {})
    cur_src, rec_src = cur_p.get("source", ""), rec_p.get("source", "")
    # A member-direct fund (no adviser servicing/tools at all — the member deals with the
    # platform directly) genuinely has no answer for Adviser Tools rows, which is a
    # DIFFERENT, stronger claim than "not stated" (unknown/not yet fetched). Bank entries
    # opt in explicitly ("member_direct": true); a scenario override can set it too.
    cur_member_direct = bool(cur_p.get("member_direct") or override.get("current_member_direct"))
    rec_member_direct = bool(rec_p.get("member_direct") or override.get("recommended_member_direct"))
    focus = set(override.get("focus") or [])

    current_label_early = override.get("current_label") or cur_p.get("name") or "Current"
    cur_fund_id = override.get("current_label") or cur_key or "the current fund"
    rec_fund_id = override.get("recommended_label") or rec_key or "the recommended fund"
    cur_flag_value = _unbanked_flag(cur_fund_id) if cur_unbanked else NOT_STATED
    rec_flag_value = _unbanked_flag(rec_fund_id) if rec_unbanked else NOT_STATED

    sections = []
    for cat in taxonomy:
        is_adviser_tools = cat["category"] == ADVISER_TOOLS_CATEGORY
        rows = []
        for feat in cat["features"]:
            if focus and feat not in focus:
                continue
            cv, cs = _resolve(cur_feats, ov_cur, feat, cur_src)
            rv, rs = _resolve(rec_feats, ov_rec, feat, rec_src)
            if cv is None and rv is None and not is_adviser_tools:
                continue
            if is_adviser_tools and cur_member_direct:
                cv, cs = NOT_APPLICABLE_MEMBER_DIRECT, ""
            if is_adviser_tools and rec_member_direct:
                rv = NOT_APPLICABLE_MEMBER_DIRECT
            if cv is None and rv is None:
                continue
            rows.append({
                "feature": feat,
                "current": cv if cv is not None else cur_flag_value,
                "current_source": cs if cv is not None else "",
                "recommended": rv if rv is not None else rec_flag_value,
            })
        if rows:
            sections.append({"category": cat["category"], "rows": rows})
    if not sections:
        # Truly nothing to show on either side (e.g. an empty/broken bank) — this is
        # the only remaining case that skips the section outright.
        return None

    current_label = current_label_early
    flag = None
    if cur_unbanked:
        # Prefer the actual fund identity (label, else the resolved product key) over the
        # generic column label "Current" — the flag is useless if it doesn't say WHICH
        # fund needs fetching.
        flag = (f"⚠ {cur_fund_id} is not yet in the features bank — every row below reads "
                f"a hard [FLAG:] until someone fetches its PDS/ProductRex and adds it "
                f"(see SKILL.md Step 4b: `manage_features_bank.py set-platform`). "
                f"Flag this to the paraplanner rather than leaving it unnoticed.")

    return {
        "current_label": current_label,
        "recommended_label": override.get("recommended_label") or rec_p.get("name") or "Recommended",
        "dash_source": rec_src or rec_p.get("source", ""),
        "dash_as_at": rec_p.get("as_at", ""),
        "sections": sections,
        "current_unbanked": cur_unbanked,
        "recommended_unbanked": rec_unbanked,
        "flag_message": flag,
    }
