"""Calculations and table content for the Prosperum native templates.

Every money/percentage table is computed here from ONE source (the household's holdings list), so the
valuation, asset-allocation and management-cost tables can never disagree, and subtotals always add up.
The 2026 Prosperum documents printed totals that did not add up, "broadly in line" next to 30-60 point
variances, internal XPLAN labels and 0.00% profiles; the rules below exist to stop each of those.

A "part" is what a template slot is replaced with:
    ("para", text, style)                          a paragraph (style None = Normal)
    ("table", head, rows, kinds, aligns, widths)   kinds[i] in row|group1|group2|group3|subtotal|total|grand
Errors that must stop the document are raised as Blocked.
"""
import re
from datetime import date, timedelta

DEFENSIVE = ["Domestic Cash", "Domestic Fixed Interest", "International Cash", "International Fixed Interest"]
GROWTH = ["Domestic Equity", "Domestic Property", "International Equity", "International Property"]
OTHER = ["Alternative", "Other"]
CLASSES = DEFENSIVE + GROWTH + OTHER
CLASS_ALIASES = {"blended": "Other", "cash": "Domestic Cash", "australian equities": "Domestic Equity",
                 "australian shares": "Domestic Equity", "international shares": "International Equity",
                 "fixed interest": "Domestic Fixed Interest", "property": "Domestic Property",
                 "alternatives": "Alternative"}
# XPLAN / platform noise that must never reach a client document
LABEL_NOISE = re.compile(r"\s*\((?:DO NOT USE|No Pricing|do not use)\)|\bDelete\s+\w+\b|^\s*Default\s*$|^\s*None\s+", re.I)
DEFAULT_THRESHOLD = 10.0      # percentage points on Total Defensive Assets; owner to confirm (roa_spec 1.4.4)


class Blocked(Exception):
    """The document must not be produced until the inputs are fixed."""


# ---------------------------------------------------------------- formatting
def money(v):
    v = round(float(v), 2)
    return f"$({abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def pct(v, dp=2):
    return f"{float(v):.{dp}f}%"


def long_date(d):
    """'2026-09-29' or date -> '29 September 2026' (leading zero kept: '01 October 2021')."""
    if isinstance(d, str):
        d = date.fromisoformat(d[:10])
    return d.strftime("%d %B %Y")


def clean_label(s):
    s = LABEL_NOISE.sub("", str(s or "")).strip(" -")
    return re.sub(r"\s{2,}", " ", s)


def norm_class(c):
    c = str(c or "").strip()
    if c in CLASSES:
        return c
    return CLASS_ALIASES.get(c.lower(), "Other")


# ---------------------------------------------------------------- holdings
def holdings_by_entity(portfolio):
    """portfolio: [{"entity", "accounts": [{"name", "holdings": [{"name", "class", "value", "mc_pct"?}]}]}]
    -> cleaned copy: zero lines and N/A rows dropped, labels cleaned, classes normalised."""
    out = []
    for e in portfolio or []:
        accts = []
        for a in e.get("accounts", []):
            hs = []
            for h in a.get("holdings", []):
                name = clean_label(h.get("name"))
                val = float(h.get("value") or 0)
                if not name or name.upper() == "N/A" or abs(val) < 0.005:
                    continue
                hs.append({**h, "name": name, "class": norm_class(h.get("class")), "value": val})
            if hs:
                accts.append({**a, "name": clean_label(a.get("name")), "holdings": hs})
        if accts:
            out.append({**e, "entity": clean_label(e.get("entity")), "accounts": accts})
    if not out:
        raise Blocked("portfolio is empty: a portfolio ROA needs at least one holding")
    return out


def valuation_parts(portfolio, heading_suffix=""):
    ents = holdings_by_entity(portfolio)
    rows, kinds, grand = [], [], 0.0
    for e in ents:
        rows.append([e["entity"], ""]); kinds.append("group1")
        etot = 0.0
        for a in e["accounts"]:
            rows.append([a["name"], ""]); kinds.append("group2")
            sub = 0.0
            for cls in CLASSES:
                hs = [h for h in a["holdings"] if h["class"] == cls]
                if not hs:
                    continue
                rows.append([cls, ""]); kinds.append("group3")
                for h in hs:
                    rows.append([h["name"], money(h["value"])]); kinds.append("row")
                    sub += h["value"]
            rows.append(["Subtotal", money(sub)]); kinds.append("subtotal")
            etot += sub
        rows.append([f"Total for {e['entity']}", money(etot)]); kinds.append("total")
        grand += etot
    rows.append(["Total Portfolio Valuation" + heading_suffix, money(grand)]); kinds.append("grand")
    return [("table", ["Investment", "Amount ($)"], rows, kinds, ["left", "right"], [13.5, 4.5])], grand


def current_allocation(entity):
    tot = sum(h["value"] for a in entity["accounts"] for h in a["holdings"])
    by = {c: 0.0 for c in CLASSES}
    for a in entity["accounts"]:
        for h in a["holdings"]:
            by[h["class"]] += h["value"]
    return {c: (by[c] / tot * 100 if tot else 0.0) for c in CLASSES}, tot


def _combine(ents):
    tot = sum(t for _, t in ents)
    return {c: (sum(cur[c] * t for cur, t in ents) / tot if tot else 0.0) for c in CLASSES}


def allocation_assessment(label, current, profile, threshold, reason):
    """-> (commentary sentence, outside_threshold, missing_reason_code or None)"""
    var = {c: current[c] - profile.get(c, 0.0) for c in CLASSES}
    def_var = sum(var[c] for c in DEFENSIVE)
    big = max(CLASSES, key=lambda c: abs(var[c]))
    if abs(var[big]) < 1.0:
        return ("Your current asset allocation is in line with your recommended investment strategy and asset allocation.",
                False, None)
    word = "overweight" if var[big] > 0 else "underweight"
    if abs(def_var) <= threshold:
        return (f"Whilst your current portfolio is {word} in {big.lower()} assets, your overall asset allocation is broadly "
                "in line with your recommended investment strategy and asset allocation.", False, None)
    code = "AllocationReason_" + re.sub(r"\W+", "", label)
    because = reason if reason else "{{" + code + "}}"
    side = "defensive" if def_var > 0 else "growth"
    return (f"Your portfolio is currently {word} in {big.lower()} assets by {abs(var[big]):.2f}% and holds "
            f"{abs(def_var):.2f}% more {side} assets than your recommended asset allocation. "
            f"We have not recommended changes at this time because {because}", True, None if reason else code)


def allocation_parts(portfolio, allocation, mode="roa"):
    """allocation: {"profile_name", "profile": {class: %}  (household default),
                    "entity_profiles": {entity: {class: %}}, "threshold": 10, "reasons": {entity|'combined': text}}
    Returns (parts, any_outside, missing_codes). A profile that sums to 0 is a hard stop (the 2026 docs printed 0.00%
    profiles with 'broadly in line'); entities without their own profile use the household profile and say so."""
    allocation = allocation or {}
    base = {norm_class(k): float(v) for k, v in (allocation.get("profile") or {}).items()}
    if abs(sum(base.values()) - 100) > 0.5:
        raise Blocked(f"household risk-profile allocation must total 100% (got {sum(base.values()):.2f}%)")
    thr = float(allocation.get("threshold", DEFAULT_THRESHOLD))
    reasons = allocation.get("reasons") or {}
    ents = holdings_by_entity(portfolio)
    parts, outside, missing, combo, combo_prof = [], False, [], [], []
    ranges = {norm_class(k): (float(v[0]), float(v[1])) for k, v in (allocation.get("ranges") or {}).items()}
    if mode == "review" and not ranges:
        raise Blocked("an annual review needs allocation.ranges (min/max per asset class) for its commentary")
    head = ["Asset Allocation", "Current", "Profile", "Variance"]
    for i, e in enumerate(ents + ([None] if len(ents) > 1 else [])):
        if e is None:
            label, cur = "Combined Asset Allocation - All Entities", _combine(combo)
            prof, note = _combine(combo_prof), ""      # value-weighted average of the entity profiles (review_spec A6.3)
        else:
            label = e["entity"]
            cur, tot = current_allocation(e)
            combo.append((cur, tot))
            own = (allocation.get("entity_profiles") or {}).get(e["entity"])
            prof = {norm_class(k): float(v) for k, v in own.items()} if own else base
            note = "" if own else f" (assessed against your household {allocation.get('profile_name', 'risk')} profile)"
            if own and abs(sum(prof.values()) - 100) > 0.5:
                raise Blocked(f"risk-profile allocation for {label} must total 100%")
            combo_prof.append(({c: prof.get(c, 0.0) for c in CLASSES}, tot))
        parts.append(("para", "Asset Allocation" if i == 0 else "Asset Allocation (Continued)", "Heading 3"))
        parts.append(("para", f"{label}{note}:", None))
        rows, kinds = [], []
        for grp, cls_list in (("Defensive Assets", DEFENSIVE), ("Growth Assets", GROWTH), ("Other Assets", OTHER)):
            for c in cls_list:
                rows.append([c, pct(cur[c]), pct(prof.get(c, 0)), pct(cur[c] - prof.get(c, 0))]); kinds.append("row")
            sc, sp = sum(cur[c] for c in cls_list), sum(prof.get(c, 0) for c in cls_list)
            rows.append([f"Total for {grp}", pct(sc), pct(sp), pct(sc - sp)]); kinds.append("subtotal")
        parts.append(("table", head, rows, kinds, ["left", "right", "right", "right"], [8.5, 3.2, 3.2, 3.2]))
        if mode == "review":
            text, out, miss = review_assessment(cur, prof, ranges, allocation.get("profile_name", ""),
                                                float(allocation.get("growth_threshold", 5.0)))
        else:
            text, out, miss = allocation_assessment(label, cur, prof, thr, reasons.get(label if e else "combined"))
        parts.append(("para", text, None))
        outside |= out
        if miss:
            missing.append(miss)
    return parts, outside, missing


def review_assessment(cur, prof, ranges, profile_name, growth_threshold):
    """Annual review commentary (review_spec A6.3): range-based, and never recommends anything (a review is not advice).
    growth_threshold (default 5.00 points) is a placeholder for Prosperum / Banyan to set."""
    var = {c: cur[c] - prof.get(c, 0.0) for c in CLASSES}
    gvar = sum(var[c] for c in GROWTH)
    out = []
    for c in CLASSES:
        lo, hi = ranges.get(c, (0.0, 0.0) if prof.get(c, 0.0) == 0 else (prof[c], prof[c]))
        if cur[c] < lo - 0.005 or cur[c] > hi + 0.005:
            out.append(f"{c.lower()} {cur[c]:.2f}% (range {lo:.0f}-{hi:.0f}%)")
    if out:
        return (f"Your current asset allocation is outside the ranges for your ‘{profile_name}’ investment strategy: "
                + "; ".join(out) + ". We will discuss whether any changes are appropriate at our meeting.", True, None)
    if abs(gvar) > growth_threshold:
        return (f"Your current asset allocation is within the ranges for each asset class, but your growth assets are "
                f"{abs(gvar):.2f}% {'above' if gvar > 0 else 'below'} your ‘{profile_name}’ benchmark. "
                "We will discuss this at our meeting.", True, None)
    big = max(CLASSES, key=lambda c: abs(var[c]))
    return (f"Your current asset allocation is within the ranges for your ‘{profile_name}’ investment strategy. "
            f"The largest difference is {big.lower()} at {var[big]:+.2f}%.", False, None)


def benchmark_parts(allocation):
    """A4 benchmark table, built from the same profile and ranges the allocation tables use (so they cannot disagree)."""
    prof = {norm_class(k): float(v) for k, v in (allocation.get("profile") or {}).items()}
    ranges = {norm_class(k): (float(v[0]), float(v[1])) for k, v in (allocation.get("ranges") or {}).items()}
    rows, kinds = [], []
    for grp, cls_list in (("Defensive Assets", DEFENSIVE), ("Growth Assets", GROWTH)):
        for c in cls_list:
            p = prof.get(c, 0.0)
            lo_hi = ranges.get(c)
            rows.append([c, pct(p)] + ([pct(lo_hi[0]), pct(lo_hi[1])] if lo_hi and p else ["–", "–"])); kinds.append("row")
        rows.append([f"Total for {grp}", pct(sum(prof.get(c, 0.0) for c in cls_list)), "", ""]); kinds.append("subtotal")
    rows.append(["Total", pct(sum(prof.values())), "", ""]); kinds.append("grand")
    return [("table", ["Asset Class", "Recommended Target Asset Allocation", "Minimum", "Maximum"], rows, kinds,
             ["left", "right", "right", "right"], [6.5, 5.1, 3.2, 3.2])]


def management_cost_parts(portfolio):
    """MC table from the same holdings (mc_pct per holding; cash/TD default 0). Grand total added for >1 entity."""
    ents = holdings_by_entity(portfolio)
    rows, kinds, g_val, g_mc = [], [], 0.0, 0.0
    for e in ents:
        rows.append([e["entity"], "", "", ""]); kinds.append("group1")
        ev, em = 0.0, 0.0
        for a in e["accounts"]:
            rows.append([a["name"], "", "", ""]); kinds.append("group2")
            sv, sm = 0.0, 0.0
            for h in a["holdings"]:
                mp = float(h.get("mc_pct") or 0.0)
                m = h["value"] * mp / 100 if h["value"] > 0 else 0.0
                rows.append([h["name"], money(h["value"]), pct(mp), money(m)]); kinds.append("row")
                sv += h["value"]; sm += m
            rows.append(["Subtotal", money(sv), pct(sm / sv * 100 if sv else 0), money(sm)]); kinds.append("subtotal")
            ev += sv; em += sm
        rows.append([f"Total Fees for {e['entity']}", money(ev), pct(em / ev * 100 if ev else 0), money(em)]); kinds.append("total")
        g_val += ev; g_mc += em
    if len(ents) > 1:
        rows.append(["Total Management Costs - all entities", money(g_val), pct(g_mc / g_val * 100 if g_val else 0), money(g_mc)])
        kinds.append("grand")
    return [("table", ["Investment", "Amount ($)", "MCs* (%)", "MCs* ($)"], rows, kinds,
             ["left", "right", "right", "right"], [8.6, 3.4, 2.6, 3.4])]


# ---------------------------------------------------------------- investment switch
SHARE_LIKE = re.compile(r"\b(ETF|shares?|listed|ASX|Limited|Ltd|Inc\.?|Corporation|Group)\b", re.I)


def trades_parts(trades, kind):
    """trades: [{"entity","account","name","class","amount","cgt"?}] -> Sales or Purchases table, totals per account."""
    if not trades:
        return [("para", f"There are no {kind.lower()} recommended.", None)], 0.0
    rows, kinds, grand = [], [], 0.0
    by_acct = {}
    for t in trades:
        by_acct.setdefault((clean_label(t.get("entity")), clean_label(t.get("account"))), []).append(t)
    for (ent, acct), ts in by_acct.items():
        rows.append([f"{ent} - {acct}" if ent else acct, ""]); kinds.append("group2")
        sub = sum(float(t["amount"]) for t in ts)
        for t in ts:
            rows.append([clean_label(t["name"]), money(float(t["amount"]))]); kinds.append("row")
        rows.append(["Subtotal", money(sub)]); kinds.append("subtotal")
        grand += sub
    rows.append([f"Total {kind}", money(grand)]); kinds.append("grand")
    return [("table", ["Investment", "Amount ($)"], rows, kinds, ["left", "right"], [13.5, 4.5])], grand


def switch_checks(sales, purchases, cash_available=0.0, tolerance=1.0):
    """Purchases must be funded by sales + stated available cash (the 2026 docs sold 3x what they bought unexplained)."""
    s = sum(float(t["amount"]) for t in sales or [])
    p = sum(float(t["amount"]) for t in purchases or [])
    if p > s + float(cash_available) + tolerance:
        raise Blocked(f"purchases {money(p)} exceed sales {money(s)} plus available cash {money(cash_available)}")
    return s, p


def involves_shares(trades):
    return any(SHARE_LIKE.search(str(t.get("name", ""))) or str(t.get("type", "")).lower() in ("share", "etf")
               for t in trades or [])


