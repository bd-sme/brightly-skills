"""ROA - Investment Switch: proposed asset allocation and the rule-driven wording switches (roa_spec.md section 3).

In the 2026 switch ROAs every bank of reasons/alternatives was printed whole: "help meet your ongoing pension
payments" on trust and accumulation accounts, "reduced your overweight cash" when cash went into a term deposit
(still cash), "costs may decrease" after buying an ETF with cash, brokerage "deemed not applicable" when shares were
traded. Each bank entry is now switched on only when the numbers make it true.

Trades need a "type": cash | td | managed_fund | etf | share | private_credit | other.
"""
import re

from calc import (CLASSES, DEFENSIVE, DEFAULT_THRESHOLD, GROWTH, OTHER, Blocked, _combine, allocation_assessment,
                  current_allocation, holdings_by_entity, money, norm_class, pct)

LISTED = {"etf", "share"}
TYPES = {"cash", "td", "managed_fund", "etf", "share", "private_credit", "other"}


def _household(pf):
    ents = holdings_by_entity(pf)
    return _combine([current_allocation(e) for e in ents])


def _mc_total(pf):
    return sum(h["value"] * float(h.get("mc_pct") or 0) / 100
               for e in holdings_by_entity(pf) for a in e["accounts"] for h in a["holdings"] if h["value"] > 0)


def proposed_allocation_parts(current_pf, proposed_pf, allocation):
    """Current | Proposed | Profile | Variance (Variance = Proposed - Profile), per entity and combined."""
    allocation = allocation or {}
    base = {norm_class(k): float(v) for k, v in (allocation.get("profile") or {}).items()}
    if abs(sum(base.values()) - 100) > 0.5:
        raise Blocked("household risk-profile allocation must total 100%")
    thr = float(allocation.get("threshold", DEFAULT_THRESHOLD))
    reasons = allocation.get("proposed_reasons") or {}
    cur_ents = {e["entity"]: e for e in holdings_by_entity(current_pf)}
    prop_ents = holdings_by_entity(proposed_pf)
    parts = [("para", "Upon implementation of our recommendations, the asset allocation of your portfolio will be as shown below:", None)]
    missing, combo_c, combo_p = [], [], []
    head = ["Asset Allocation", "Current", "Proposed", "Profile", "Variance"]
    for i, e in enumerate(prop_ents + ([None] if len(prop_ents) > 1 else [])):
        if e is None:
            label, cur, prop, prof = "Combined Asset Allocation - All Entities", _combine(combo_c), _combine(combo_p), base
        else:
            label = e["entity"]
            prop, ptot = current_allocation(e)
            if label in cur_ents:
                cur, ctot = current_allocation(cur_ents[label])
            else:
                cur, ctot = {c: 0.0 for c in CLASSES}, 0.0
            combo_c.append((cur, ctot)); combo_p.append((prop, ptot))
            own = (allocation.get("entity_profiles") or {}).get(label)
            prof = {norm_class(k): float(v) for k, v in own.items()} if own else base
        parts.append(("para", f"{label}:", None))
        rows, kinds = [], []
        for grp, cls_list in (("Defensive Assets", DEFENSIVE), ("Growth Assets", GROWTH), ("Other Assets", OTHER)):
            for c in cls_list:
                rows.append([c, pct(cur[c]), pct(prop[c]), pct(prof.get(c, 0)), pct(prop[c] - prof.get(c, 0))]); kinds.append("row")
            sc = sum(cur[c] for c in cls_list)
            sp = sum(prop[c] for c in cls_list)
            sf = sum(prof.get(c, 0) for c in cls_list)
            rows.append([f"Total for {grp}", pct(sc), pct(sp), pct(sf), pct(sp - sf)]); kinds.append("subtotal")
        parts.append(("table", head, rows, kinds, ["left", "right", "right", "right", "right"], [6.6, 2.8, 2.8, 2.8, 2.8]))
        text, _, miss = allocation_assessment(label, prop, prof, thr, reasons.get(label if e else "combined"))
        parts.append(("para", text.replace("Your portfolio is currently", "After these changes your portfolio will be")
                      .replace("We have not recommended changes at this time because", "This is appropriate because")
                      .replace("Whilst your current portfolio", "Whilst your proposed portfolio")
                      .replace("Your current asset allocation is", "Your proposed asset allocation is"), None))
        if miss:
            missing.append(miss)
    return parts, missing


def derive(current_pf, proposed_pf, allocation, sales, purchases):
    """-> (switches, values) for the switch template's rule-driven banks."""
    for t in (sales or []) + (purchases or []):
        if t.get("type") not in TYPES:
            raise Blocked(f"trade {t.get('name')!r} needs a type, one of {sorted(TYPES)}")
    allocation = allocation or {}
    base = {norm_class(k): float(v) for k, v in (allocation.get("profile") or {}).items()}
    thr = float(allocation.get("threshold", DEFAULT_THRESHOLD))
    cur, prop = _household(current_pf), _household(proposed_pf)
    def_gap = lambda a: abs(sum(a[c] for c in DEFENSIVE) - sum(base.get(c, 0) for c in DEFENSIVE))
    cash = "Domestic Cash"
    trades = (sales or []) + (purchases or [])
    listed = [t for t in trades if t["type"] in LISTED]
    mf = [t for t in trades if t["type"] == "managed_fund"]
    mc_now, mc_new = _mc_total(current_pf), _mc_total(proposed_pf)
    growth_up = sum(prop[c] for c in GROWTH) - sum(cur[c] for c in GROWTH) > 0.5
    sw = {
        "SharesTraded": bool(listed), "NoSharesTraded": not listed,
        "ManagedFundsTraded": bool(mf),
        "CashReduced": prop[cash] < cur[cash] - 0.5 and cur[cash] > base.get(cash, 0),
        "CashWasOverweight": cur[cash] > base.get(cash, 0) + 0.5,
        "Realigned": def_gap(prop) < def_gap(cur) - 0.5,
        "CurrentOutsideThreshold": def_gap(cur) > thr,
        "AnySales": bool(sales),
        "MoreGrowthRisk": growth_up,
        "TermOrCreditProduct": any(t["type"] in ("td", "private_credit") for t in purchases or []),
        "PrivateCredit": any(t["type"] == "private_credit" for t in purchases or []),
        "CostChange": abs(mc_new - mc_now) >= 1.0,
    }
    vals = {"CostDirection": "increase" if mc_new > mc_now else "decrease",
            "CurrentManagementCosts": money(mc_now), "ProposedManagementCostsTotal": money(mc_new)}
    return sw, vals
