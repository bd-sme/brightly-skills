#!/usr/bin/env python3
"""
parse_money() — the single, canonical dollar/income parser for the whole pipeline.

Before 2026-09-02, kycnote, inscalc, preflight and newsoatool each had their own
ad-hoc dollar parser. The worst of them (inscalc's income fallback) summed raw
digit tokens with NO "k"/"m" magnitude multiplier: "$195k Base Salary + 120k Bonus
($300k total)" parsed as $195 + $300 = $495 — a real production incident (the
Lange case, 2026-09-02) that fed straight into the insurance needs calculator and
produced a $29/month IP recommendation instead of ~$17,500/month. This module
replaces every one of those parsers.

Deploy this file alongside its consumers (kycnote/scripts, inscalc/scripts,
newsoatool) — see each skill's `_shared_dir()` helper for how it's located.
"""
import re

_NUM = r"\d[\d,]*(?:\.\d+)?"
_SUFFIX = r"[kKmM]?"
_TOKEN = re.compile(rf"\$?\s*({_NUM})\s*({_SUFFIX})")
_RANGE = re.compile(
    rf"\$?\s*({_NUM})\s*({_SUFFIX})\s*(?:to|-|–|—)\s*\$?\s*({_NUM})\s*({_SUFFIX})",
    re.IGNORECASE,
)
_TOTAL_WORD = re.compile(r"\btotal\b", re.IGNORECASE)
_FREQUENCY = re.compile(
    r"\b(per\s*month|per\s*annum|p\.?a\.?|monthly|annually|p\.?m\.?)\b", re.IGNORECASE
)


def _scale(num_str, suffix):
    v = float(num_str.replace(",", ""))
    if suffix:
        s = suffix.lower()
        if s == "k":
            v *= 1_000
        elif s == "m":
            v *= 1_000_000
    return v


def _detect_frequency(text):
    m = _FREQUENCY.search(text)
    if not m:
        return None
    tok = m.group(1).lower().replace(" ", "").replace(".", "")
    if tok in ("permonth", "monthly", "pm"):
        return "monthly"
    if tok in ("perannum", "annually", "pa"):
        return "annual"
    return None


def parse_money(text, cutoff=None):
    """Parse a dollar figure out of free text — a bare number, a $-prefixed figure
    with a k/K/m/M magnitude suffix, a range ("$120,000 to $150,000"), or a
    composite sum of several figures ("$195k Base + $120k Bonus").

    Returns a dict:
        value            — the resolved float, or None if nothing parseable was found
        is_composite      — True if more than one money token contributed to `value`
        is_range          — True if any contributing token was a range (low end used)
        source            — "explicit_total" | "component_sum" | "single_value" | None
        components        — list of the individual token values that were summed
                             (or [value] for a single, non-composite figure)
        frequency         — "monthly" | "annual" | None — a "per month"/"per annum"/
                             "p.a." phrase detected in the text. Magnitude is NEVER
                             auto-converted between frequencies — the caller decides
                             what to do with this, since guessing would silently
                             change a client figure.
        raw               — the original text

    Rule for composite figures with no explicit total: an explicit total ALWAYS
    wins over summing components (e.g. "($300k total)" -> 300000, ignoring the
    $195k/$120k it's a total of). Without an explicit total, every money token
    found is summed; a range contributes its LOW end to the sum (conservative) and
    sets is_range=True so the caller knows this is an estimate, not a precise
    figure.
    """
    result = {
        "value": None, "is_composite": False, "is_range": False,
        "source": None, "components": [], "frequency": None, "raw": text,
    }
    if text is None:
        return result
    if isinstance(text, (int, float)):
        result["value"] = float(text)
        result["source"] = "single_value"
        result["components"] = [float(text)]
        return result

    s = str(text).strip()
    if not s:
        return result
    result["frequency"] = _detect_frequency(s)

    # 1. Explicit total — the nearest money token (or range) preceding the word
    # "total" wins outright, regardless of any other figures in the text.
    total_match = _TOTAL_WORD.search(s)
    if total_match:
        prefix = s[: total_match.start()]
        # Look for a range ending near the "total" marker first (wider net), else
        # the nearest single token.
        range_matches = list(_RANGE.finditer(prefix))
        token_matches = list(_TOKEN.finditer(prefix))
        if range_matches and (not token_matches or range_matches[-1].end() >= token_matches[-1].end()):
            rm = range_matches[-1]
            lo = _scale(rm.group(1), rm.group(2))
            result.update(value=lo, is_composite=True, is_range=True,
                          source="explicit_total", components=[lo])
            return result
        if token_matches:
            tm = token_matches[-1]
            val = _scale(tm.group(1), tm.group(2))
            result.update(value=val, is_composite=True, source="explicit_total",
                          components=[val])
            return result

    # 2. No explicit total — sum every money token found (ranges contribute their
    # low end), tracking which spans were already consumed by a range so a plain
    # single-token pass doesn't double-count its endpoints.
    consumed = []
    components = []
    is_range = False
    for rm in _RANGE.finditer(s):
        lo = _scale(rm.group(1), rm.group(2))
        components.append(lo)
        consumed.append((rm.start(), rm.end()))
        is_range = True
    for tm in _TOKEN.finditer(s):
        if any(a <= tm.start() < b for a, b in consumed):
            continue
        if not tm.group(1):
            continue
        components.append(_scale(tm.group(1), tm.group(2)))

    if not components:
        return result

    total = sum(components)
    result.update(
        value=total,
        is_composite=len(components) > 1,
        is_range=is_range,
        source="component_sum" if len(components) > 1 else "single_value",
        components=components,
    )
    return result


def parse_money_value(text):
    """Convenience wrapper — just the float (or None), for call sites that don't
    need the composite/range metadata."""
    return parse_money(text)["value"]
