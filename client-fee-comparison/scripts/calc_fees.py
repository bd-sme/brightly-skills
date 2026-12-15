#!/usr/bin/env python3
"""Deterministic fee engine for the client-fee-comparison skill.

Usage: python calc_fees.py scenario.json [--json]

Reads a scenario (see references/scenario-schema.md), computes every fee per
account per RG 97 category, and prints a human-readable breakdown plus totals
and deltas. --json prints machine-readable output instead.
"""
import copy
import json
import sys
from pathlib import Path

DATA_FILE = Path(__file__).resolve().parent.parent / "data" / "platform_fees.json"
INV_FILE = Path(__file__).resolve().parent.parent / "data" / "investment_fees.json"
sys.path.insert(0, str(Path(__file__).resolve().parent))
from mstar_location import find_mstar_file  # noqa: E402  (licensed data; may live outside the repo)
from super_screener import find_super_screener, load_super_screener, norm_name  # noqa: E402
from listed_export import find_listed_export, load_listed_export  # noqa: E402
PEARL_FILE = Path(__file__).resolve().parent.parent / "data" / "dash_pearl_portfolios.json"


def load_pearl():
    return json.loads(PEARL_FILE.read_text(encoding="utf-8")) if PEARL_FILE.exists() else {}


def _slug(name):
    import re
    return re.sub(r"[^a-z0-9]+", "_", str(name).lower()).strip("_")


def resolve_pearl_portfolio(account):
    """If the account names a `pearl_portfolio`, fill its investment ICR and the
    DASH managed-account (MDA) fees from data/dash_pearl_portfolios.json — the
    recommended side of a Pearl comparison. Explicit `investments`/`mda` on the
    account still win. Returns the (possibly modified) account dict."""
    name = account.get("pearl_portfolio")
    if not name:
        return account
    data = load_pearl()
    ports = data.get("portfolios", {})
    key = _slug(name)
    # match on slug key, factsheet name, client-facing name, model code, or any alias
    # (client-facing SOA names: Pearl Lite = Pearl X (SAA); Pearl X = Pearl X (DAA))
    entry = ports.get(key)
    if entry is None:
        for v in ports.values():
            candidates = {_slug(v["name"]), _slug(v.get("client_name", ""))} \
                | {_slug(a) for a in v.get("aliases", [])}
            if key in candidates or v.get("model_code") == name:
                entry = v
                break
    if entry is None:
        known = sorted({v.get("client_name", v["name"]) for v in ports.values()})
        raise KeyError(
            f"Pearl portfolio '{name}' not in data/dash_pearl_portfolios.json. "
            f"Known (client names): {', '.join(known)}. Refresh with build_pearl_data.py.")
    account = dict(account)
    account.setdefault("investments",
                       [{"name": entry.get("client_name") or entry["name"], "weight": 1.0,
                         "icr_pct": entry["icr_pct"]}])
    if entry.get("is_mda") and "mda" not in account:
        op = data.get("mda_operator", {})
        # Pearl Lite (Pearl X SAA) carries the management fee only; Pearl X (DAA)
        # and Pearl Plus also carry the DASH MDA operator admin + provider fees.
        applies = entry.get("mda_operator_applies", True)
        account["mda"] = {
            "name": op.get("name", "DASH Investment Services"),
            "admin_fixed_pa": op.get("admin_fixed_pa", 0) if applies else 0,
            "provider_pct": op.get("provider_pct", 0) if applies else 0,
            "management_pct": entry["mda_management_pct"],
        }
    # One-off establishment transaction costs for the DASH implementation (DASH PDS: 0.11%
    # brokerage on listed/ETF holdings + underlying managed-fund buy/sell spreads; no switching
    # fee). Stored per model as net %-of-balance in dash_pearl_portfolios.json. Explicit account
    # activity_fees still win.
    if "activity_fees" not in account and entry.get("activity_fees"):
        account["activity_fees"] = {k: v for k, v in entry["activity_fees"].items()
                                    if k != "source"}
    return account


def load_holdings():
    return json.loads(INV_FILE.read_text()).get("holdings", {}) if INV_FILE.exists() else {}


def load_mstar():
    path = find_mstar_file()
    return json.loads(path.read_text(encoding="utf-8")).get("holdings", {}) if path else {}


def resolve_investments(investments):
    """Fill icr_pct/txn_pct from the fee tables when a holding is given by
    ticker/APIR code (or, for super options without one, by `super_option` name).
    Explicit icr_pct always wins (user-supplied PDS figures are more authoritative
    than the bundled tables)."""
    holdings = load_holdings()
    mstar = load_mstar()
    screener = None  # Super Screener export: parsed only when a holding needs it
    listed = None    # ETF/LIC export: likewise
    resolved = []
    for inv in investments:
        inv = dict(inv)
        code = (inv.get("ticker") or inv.get("code") or "").upper()
        option = (inv.get("super_option") or "").strip()
        if "icr_pct" not in inv and (code or option):
            # Priority: verified curated entry > Morningstar bulk data > Morningstar Super
            # Screener / ETF-LIC exports > unverified curated. A curated entry someone has checked against
            # the PDS beats a data feed; a current feed beats a stale indicative guess.
            cur = holdings.get(code) if code else None
            ms = mstar.get(code) if code else None
            if cur and cur.get("verified"):
                src = (cur, f"curated table ({code}, verified {cur['verified']})")
            elif ms:
                src = (ms, f"Morningstar data ({code}, basis: {ms.get('fee_basis', 'n/a')})")
            else:
                if screener is None:
                    screener = load_super_screener()
                ss = (screener["by_apir"].get(code) if code else None) or \
                     (screener["by_name"].get(norm_name(option)) if option else None)
                ls = None
                if not ss and code:
                    if listed is None:
                        listed = load_listed_export()
                    ls = listed["by_code"].get(code)
                if ss:
                    src = (ss, f"Morningstar Super Screener ({ss.get('apir') or ss['name']}, "
                               f"as at {ss.get('as_at') or 'n/a'}, basis: {ss['fee_basis']})")
                elif ls:
                    src = (ls, f"Morningstar {ls['type'].upper()} export ({code}, "
                               f"as at {ls.get('as_at') or 'n/a'}, basis: {ls['fee_basis']})")
                elif cur:
                    src = (cur, f"curated table ({code}, UNVERIFIED indicative)")
                else:
                    src = None
            if src:
                h, label = src
                inv["icr_pct"] = h["icr_pct"]
                inv.setdefault("txn_pct", h.get("txn_pct", 0))
                inv.setdefault("name", h["name"])
                inv["_source"] = label
        if "icr_pct" not in inv:
            what = f"super_option '{option}'" if option and not code else f"'{code}'"
            hint = (" Find the exact option name with: python scripts/super_screener.py search \"<fund> <option>\"."
                    if option else "")
            raise KeyError(
                f"No icr_pct for holding '{inv.get('name', code or option)}' and "
                f"{what} is not in data/investment_fees.json, the Morningstar fee file "
                f"({find_mstar_file() or 'none found'}), the Super Screener export "
                f"({find_super_screener() or 'none found'}) or the ETF/LIC export "
                f"({find_listed_export() or 'none found'}).{hint} "
                f"Supply icr_pct from the PDS/fact sheet, or add the holding to a data file.")
        resolved.append(inv)
    return resolved


def tiered_fee(balance, tiers):
    """Marginal tiered fee. Tiers: [{up_to: ceiling|null, rate}]. Balance above
    the last finite ceiling attracts 0% unless a null-ceiling tier exists."""
    fee = 0.0
    lower = 0.0
    for t in tiers:
        upper = t["up_to"] if t["up_to"] is not None else float("inf")
        if balance > lower:
            fee += (min(balance, upper) - lower) * t["rate"]
        lower = upper
    return fee


def admin_fees(product, balance, grouped_balance=None):
    """Administration fees and costs. If the platform groups linked accounts,
    the tier position is set by the grouped balance but the fee is charged
    pro-rata to this account's share (standard platform practice)."""
    tier_basis = grouped_balance if (grouped_balance and product.get("family_grouping")) else balance
    fee = tiered_fee(tier_basis, product["admin_tiers"])
    if grouped_balance and product.get("family_grouping") and grouped_balance > 0:
        fee *= balance / grouped_balance
    # admin_fee_max_pa caps the percentage-based component (e.g. "0.165% capped at $3,000")
    if product.get("admin_fee_max_pa") is not None:
        fee = min(fee, product["admin_fee_max_pa"])
    # admin_fee_min_pa is a minimum on the TOTAL account fee (% component + fixed), matching
    # PDS wording "minimum total account fee". Any uplift is absorbed into the sliding line so
    # the tiered + fixed split still sums to the account fee.
    fixed = product.get("fixed_fee_pa", 0)
    account_fee = fee + fixed
    if product.get("admin_fee_min_pa"):
        account_fee = max(account_fee, product["admin_fee_min_pa"])
    tiered_display = account_fee - fixed
    components = {
        "tiered_admin": round(tiered_display, 2),
        "fixed_account_fee": fixed,
        "expense_recovery": round(
            product.get("expense_recovery_fixed_pa", 0)
            + product.get("expense_recovery_pct", 0) * balance, 2),
        "cash_margin": round(
            product.get("cash_margin_pct", 0)
            * product.get("min_cash_pct", 0) * balance, 2),
    }
    components["total"] = round(sum(components.values()), 2)
    return components


def investment_fees(account, product, balance):
    """Weighted ICR and transaction costs. Cash allocation carries no ICR."""
    investments = account.get("investments")
    cash_pct = account.get("cash_pct", product.get("min_cash_pct", 0))
    invested = balance * (1 - cash_pct)
    if not investments:
        icr = product.get("default_icr_pct", 0)
        txn = product.get("default_txn_pct", 0)
        weights_note = "default option assumed"
    else:
        investments = resolve_investments(investments)
        wsum = sum(i["weight"] for i in investments)
        if abs(wsum - 1.0) > 0.001:
            raise ValueError(f"Investment weights sum to {wsum}, expected 1.0")
        icr = sum(i["weight"] * i["icr_pct"] for i in investments)
        txn = sum(i["weight"] * i.get("txn_pct", 0) for i in investments)
        weights_note = None
    return {
        "icr_fee": round(invested * icr, 2),
        "transaction_costs": round(invested * txn, 2),
        "effective_icr_pct": round(icr, 6),
        "note": weights_note,
    }


def adviser_fees(account, balance):
    """Ongoing + initial adviser fees. The percentage applies to `adviser_fee_basis` when
    set (partial rollover: the FULL balance being advised on, including the amount kept in
    the old fund — owner decision 2026-11-02, matching the fee agreement and the SOA's
    service-fee table), otherwise to the account's own balance. `basis` is returned so the
    tables show the percentage against the same figure the fee was charged on."""
    af = account.get("adviser_fees", {})
    basis = account.get("adviser_fee_basis") or balance
    ongoing = af.get("ongoing_fixed", 0) + af.get("ongoing_pct", 0) * basis
    return {"ongoing": round(ongoing, 2), "initial_one_off": af.get("initial", 0),
            "basis": round(basis, 2)}


def transaction_activity_fees(account, product, balance, invested, txn):
    """Transaction / member-activity fees shown under the SOA 'Transaction Fees'
    section (brokerage, switch, buy/sell). These are contingent one-offs: shown
    for transparency but EXCLUDED from the p.a. Total, per RG 97. Sourced from
    the account's `activity_fees`, falling back to the product's, then to the
    disclosed investment transaction cost for buy/sell."""
    a = account.get("activity_fees", {})
    pa = product.get("activity_fees", {})

    def g(key, default=0):
        return a.get(key, pa.get(key, default))

    brokerage = g("brokerage_fixed") + g("brokerage_pct") * invested
    switch = g("switch_fixed") + g("switch_pct") * balance
    # Buy/sell comes ONLY from an explicit buy/sell spread (activity_fees). We no longer fall
    # back to `invested * txn` — a pooled fund's disclosed ONGOING transaction cost is not a
    # one-off member buy/sell spread, and folding it in here double-counted it against the
    # ongoing investment line and put a spurious buy/sell on the current side (ProductRex shows
    # $0 there). The ongoing transaction cost still sits inside investment_fees.transaction_costs.
    buysell = g("buysell_fixed") + g("buysell_pct") * invested
    return {
        "brokerage": round(brokerage, 2),
        "switch": round(switch, 2),
        "buysell": round(buysell, 2),
        "subtotal": round(brokerage + switch + buysell, 2),
    }


def mda_fees(account, balance):
    """Managed-account / MDA layer (e.g. DASH Investment Services). Returns None
    when the account has no MDA. INCLUDED in the product Total."""
    m = account.get("mda")
    if not m:
        return None
    admin = m.get("admin_fixed_pa", 0)
    provider = m.get("provider_pct", 0) * balance
    management = m.get("management_pct", 0) * balance
    return {
        "name": m.get("name", "Managed account"),
        "admin": round(admin, 2),
        "provider": round(provider, 2),
        "management": round(management, 2),
        "provider_pct": m.get("provider_pct", 0),
        "management_pct": m.get("management_pct", 0),
        "total": round(admin + provider + management, 2),
    }


def load_products():
    return json.loads(DATA_FILE.read_text())["products"]


PDS_INDEX_FILE = DATA_FILE.parent / "superfund_pds_index.json"
_pds_warned = set()


def pds_currency_warning(key, prod, index=None):
    """A warning when a product's fees are older than the latest PDS in the Superfund PDS
    folder (2026-11-09: fees must come from the LATEST PDS). Returns the message or None.

    `superfund_pds_index.json` records each fund's `latest_pds_date` from the filename's
    YYYYMMDD prefix; a newer PDS than the product's `as_at` means the fee schedule may
    have changed (e.g. DASH: expense recovery 0.03% -> 0.05% in the 1 Oct 2026 PDS)."""
    if index is None:
        try:
            index = json.loads(PDS_INDEX_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
    for entry in (index.get("funds") or {}).values():
        latest = entry.get("latest_pds_date")
        if entry.get("product_key_hint") == key and latest and latest > str(prod.get("as_at") or ""):
            return (f"⚑ {prod.get('name', key)}: fees are as at {prod.get('as_at') or 'unknown'}, but the "
                    f"Superfund PDS folder has a newer PDS dated {latest} ({entry.get('latest_pds')}). "
                    f"Re-verify the fees against it and update platform_fees.json before relying on them.")
    return None


def resolve_product(account, products):
    if "custom_fees" in account:
        cf = account["custom_fees"]
        # `admin_tiers` (the sliding %) is always required, explicitly, even when it's a
        # single zero-rate tier. This is deliberately NOT relaxed just because
        # `fixed_fee_pa` is present: a caller can set `fixed_fee_pa: 0` (a real value, not
        # an omission) while still forgetting the tiered component entirely — that
        # combination previously slipped through undetected and silently zeroed the whole
        # admin line (seen in production: newsoatool's auto-derive fallback hardcodes
        # `"fixed_fee_pa": 0` and never sets admin_tiers). Refuse rather than guess: a fund
        # already in platform_fees.json (e.g. Rest, AustralianSuper) should be referenced
        # by its `product` key instead of rebuilt inline; a genuinely nil-admin custom
        # product must say so explicitly (e.g. "admin_tiers": [{"up_to": null, "rate": 0}]).
        if "admin_tiers" not in cf:
            near = _closest_product_names(cf.get("name") or account.get("product", ""), products)
            hint = f" Closest matches in platform_fees.json: {', '.join(near)}." if near else ""
            raise ValueError(
                f"custom_fees for '{cf.get('name') or account.get('product', 'this account')}' has "
                f"no 'admin_tiers' — administration fees would silently compute as $0 (or as just "
                f"the flat fee, if any, understating the fund's real cost).{hint} If this fund is "
                f"already in platform_fees.json, reference it by its `product` key instead of "
                f"custom_fees. If it genuinely charges no tiered admin fee, say so explicitly: "
                f"\"admin_tiers\": [{{\"up_to\": null, \"rate\": 0}}].")
        p = dict(cf)
        p.setdefault("name", account.get("product", "Custom product"))
        for k, default in [("admin_tiers", []), ("fixed_fee_pa", 0),
                           ("expense_recovery_fixed_pa", 0), ("expense_recovery_pct", 0),
                           ("min_cash_pct", 0), ("cash_margin_pct", 0)]:
            p.setdefault(k, default)
        return p
    key = account["product"]
    if key not in products:
        near = _closest_product_names(key, products)
        hint = f" Closest matches: {', '.join(near)}." if near else ""
        raise KeyError(
            f"Product '{key}' not in platform_fees.json.{hint} Add it (see schema in that file) "
            f"or supply 'custom_fees' inline. Known: {', '.join(sorted(products))}")
    prod = products[key]
    _warn = pds_currency_warning(key, prod)
    if _warn and key not in _pds_warned:
        _pds_warned.add(key)
        print(_warn, file=sys.stderr)
    # A quarantined product has fees that were never verified against its PDS and must
    # not silently reach an SOA's fee disclosure (s947D). Fail loud until verified —
    # distinct from the many `verified: false` "indicative but usable" entries, which are
    # NOT blocked. To lift: verify admin_tiers/expense_recovery against the current PDS,
    # set "verified": true and remove the "quarantined" flag in platform_fees.json.
    if prod.get("quarantined"):
        raise ValueError(
            f"Product '{key}' ({prod.get('name', key)}) is QUARANTINED and cannot be used in "
            f"a fee comparison: {prod.get('quarantine_reason', 'its fee schedule is not verified against the PDS')} "
            f"Verify it against the current PDS, then set verified:true and remove the quarantined flag.")
    return prod


def _name_candidates(products):
    """Map every searchable string (product key + display name) to its product key."""
    candidates = {}
    for key, p in products.items():
        candidates[key] = key
        candidates[p.get("name", key)] = key
    return candidates


def _closest_product_names(name, products, limit=3):
    """Fuzzy-match a fund name/key against known product keys and display names, so
    a near-miss (e.g. Fact Finder says "REST" or "Rest Super") surfaces the existing
    platform_fees.json entry instead of the agent silently reaching for custom_fees.
    Low cutoff (0.5) is fine here — this only produces a HINT string for a human to
    read and decide on, never an automatic substitution."""
    import difflib
    if not name:
        return []
    candidates = _name_candidates(products)
    matches = difflib.get_close_matches(str(name), candidates.keys(), n=limit, cutoff=0.5)
    seen, out = set(), []
    for m in matches:
        k = candidates[m]
        if k not in seen:
            seen.add(k)
            out.append(f"{k} ({products[k].get('name', k)})")
    return out


def find_key_by_name(name, entries, cutoff=0.72):
    """Best-confidence match of a free-text fund name (e.g. a Fact Finder cell reading
    "REST" or "AustralianSuper") to a key in ANY bank keyed the same way — a dict of
    `{key: {"name": <display name>, "type": <optional>, ...}}` — for PROGRAMMATIC
    auto-substitution (e.g. resolving a current fund before falling back to a hand-
    rolled estimate), not just a hint. Generic over which bank: `platform_fees.json`'s
    `products` and `platform_features.json`'s `platforms` share this exact shape, so
    the SAME matcher resolves either — deliberately, so a fund's fee-side and
    features-side resolution are two independent calls against two independent
    banks, not one lookup silently standing in for the other (see `find_product_key`
    and `features_layout.find_features_key`).

    A Fact Finder fund name is almost always a short abbreviation of the full display
    name ("REST" vs "Rest Super (Accumulation)", "HUB24" vs "HUB24 Super (Choice
    menu)") — those differ hugely in length, so a plain difflib ratio never clears any
    reasonable cutoff and silently fails to match (this is exactly what happened in
    production). Prefix/substring matching on an alphanumeric-only, case-insensitive
    form handles that; difflib is only a fallback for near-typos of a similar length.
    Returns the entry's key on an UNAMBIGUOUS match (exactly one candidate), else
    None — callers must treat None as "no confident match, don't guess"."""
    if not name:
        return None
    import re

    def compact(s):
        return re.sub(r"[^a-z0-9]", "", str(s).lower())

    query = compact(name)
    if not query:
        return None
    candidates = _name_candidates(entries)  # searchable string -> entry key

    def _unique(keys):
        keys = set(keys)
        return keys.pop() if len(keys) == 1 else None

    # 1. Exact match (compact) against a key or display name.
    exact = {k for s, k in candidates.items() if compact(s) == query}
    hit = _unique(exact)
    if hit:
        return hit

    # 2. Prefix match either direction — "REST" is a prefix of "reststuperaccumulation";
    # a longer Fact Finder name would have the (shorter) registered name as its prefix.
    prefix = {k for s, k in candidates.items()
              if compact(s).startswith(query) or query.startswith(compact(s))}
    hit = _unique(exact | prefix)
    if hit:
        return hit
    if exact | prefix:
        # Ambiguous — usually the same fund's accumulation vs pension entry both
        # matched (e.g. "AustralianSuper" alone matches both australiansuper_accum and
        # australiansuper_pension). Default to the Accumulation entry unless the name
        # itself says otherwise — mirroring this skill's existing Accumulation-only
        # scope (see is_accumulation) rather than leaving the tie-break to difflib's
        # raw-string ratio, which resolves it inconsistently depending on incidental
        # spacing/punctuation.
        combined = exact | prefix
        mentions_pension = bool(re.search(r"pension|income|retire|annuity", str(name), re.I))
        if not mentions_pension:
            non_pension = {k for k in combined if entries[k].get("type") != "pension"}
            hit = _unique(non_pension)
            if hit:
                return hit
        return None  # genuinely ambiguous — don't guess

    # 3. Fuzzy match as a last resort, for near-typos of comparable length (e.g.
    # "Austrailian Super"), and ONLY when prefix/exact found nothing at all — never as
    # a tie-breaker over an already-ambiguous prefix match (handled above). High
    # cutoff — a low-confidence guess must never silently substitute the wrong fund.
    import difflib
    matches = difflib.get_close_matches(str(name), candidates.keys(), n=1, cutoff=cutoff)
    return candidates[matches[0]] if matches else None


def find_product_key(name, products, cutoff=0.72):
    """`find_key_by_name` against `platform_fees.json`'s `products` bank — resolves
    the FEE-side key only. See `features_layout.find_features_key` for the
    independent features-side resolution (a different bank, a separate call —
    one must never stand in for the other)."""
    return find_key_by_name(name, products, cutoff)


def calc_account(account, products, grouped_balance=None):
    account = resolve_pearl_portfolio(account)
    product = resolve_product(account, products)
    balance = account["balance"]
    admin = admin_fees(product, balance, grouped_balance)
    inv = investment_fees(account, product, balance)
    adv = adviser_fees(account, balance)
    cash_pct = account.get("cash_pct", product.get("min_cash_pct", 0))
    invested = balance * (1 - cash_pct)
    txn = inv["transaction_costs"] / invested if invested else 0
    activity = transaction_activity_fees(account, product, balance, invested, txn)
    mda = mda_fees(account, balance)

    # Full ongoing cost the member pays each year = platform administration + investment
    # (ICR) + disclosed transaction costs + the managed-account (MDA) fees + the ongoing
    # adviser service fee. MDA was previously omitted here, which understated the all-in
    # total and the current-vs-recommended delta / dash_costs_more decision (the per-line
    # SOA comparison table was unaffected — it is built from the components below).
    ongoing_total = (admin["total"] + inv["icr_fee"] + inv["transaction_costs"]
                     + (mda["total"] if mda else 0) + adv["ongoing"])
    # Product ongoing cost as presented in the SOA comparison Total: platform
    # administration + investment (ICR) + MDA. Excludes contingent transaction
    # activity (shown separately) and adviser service fees (their own section).
    product_ongoing = admin["total"] + inv["icr_fee"] + (mda["total"] if mda else 0)
    return {
        "product": account.get("display_name") or product["name"],
        "balance": balance,
        "administration": admin,
        "investment": inv,
        "adviser": adv,
        "transaction_activity": activity,
        "mda": mda,
        "ongoing_total_pa": round(ongoing_total, 2),
        "ongoing_total_pct": round(ongoing_total / balance, 6) if balance else 0,
        "product_ongoing_pa": round(product_ongoing, 2),
        "product_ongoing_pct": round(product_ongoing / balance, 6) if balance else 0,
        "data_as_at": product.get("as_at", "user-supplied"),
        "verified": product.get("verified", "n/a"),
    }


ACCUMULATION_ALIASES = {"accumulation", "super", "superannuation", "accumulation account"}


def is_accumulation(account):
    """True if the account's `account_type` is Accumulation (or blank/omitted —
    matching soatool's Fact Finder convention of defaulting a blank Fund Type
    cell to Accumulation). Anything else (Defined Benefit, Insurance Only,
    Pension, etc.) is not a fee-comparable accumulation account."""
    t = str(account.get("account_type") or "").strip().lower()
    return t == "" or t in ACCUMULATION_ALIASES


PARTIAL_ROLLOVER_RETENTION_FLOOR = 10000.0


def _partial_rollover_config(scenario):
    """Read a scenario's `partial_rollover` declaration. Accepts `true` (use the
    default floor) or an object {retention_floor, balance_left_behind}. Returns a
    normalised {floor, left_behind} dict, or None if not declared."""
    pr = scenario.get("partial_rollover")
    if not pr:
        return None
    if pr is True:
        pr = {}
    floor = float(pr.get("retention_floor", PARTIAL_ROLLOVER_RETENTION_FLOOR))
    left = pr.get("balance_left_behind")
    return {"floor": floor, "left_behind": float(left) if left is not None else None}


def apply_partial_rollover(scenario, products):
    """Split the recommended platform for a PARTIAL rollover.

    In a partial rollover the client keeps their current fund open with a residual
    balance so an existing insurance arrangement isn't lost — only the rest is rolled
    into the recommended platform. The retained balance keeps incurring the CURRENT
    fund's fees (the flat weekly account fee dominates on a small balance), so an honest
    "recommended" cost must include them. The retained amount is `max($10,000, balance
    left behind)` — a $10k floor that keeps enough in the fund to cover ~a year of
    insurance premiums plus admin so the account isn't closed — capped at the fund's
    actual balance.

    This mirrors the holdings table's `invested = balance - retention` split, so the
    fee comparison and the holdings table reconcile to the same numbers.

    Returns (scenario, note); note is None when nothing was applied. The caller's
    scenario is never mutated."""
    cfg = _partial_rollover_config(scenario)
    cols = scenario.get("columns", [])
    if not cfg or len(cols) < 2:
        return scenario, None
    # Source = the fund being (partly) rolled over: the first Accumulation account of the
    # current (first) column — the fund whose insurance is being preserved.
    source = next((a for a in cols[0].get("accounts", []) if is_accumulation(a)), None)
    if source is None:
        return scenario, None
    total = float(source.get("balance", 0) or 0)
    if total <= 0:
        return scenario, None
    retained = max(cfg["floor"], cfg["left_behind"] or 0.0)
    retained = min(retained, total)   # can't retain more than the fund actually holds
    if retained <= 0:
        return scenario, None

    scenario = copy.deepcopy(scenario)
    cols = scenario["columns"]
    source = next(a for a in cols[0]["accounts"] if is_accumulation(a))
    rec = cols[-1]
    dest = next((a for a in rec["accounts"] if is_accumulation(a)), None)
    if dest is None:
        return scenario, None
    # The ongoing adviser fee is charged on the FULL balance being advised on, including the
    # amount kept in the old fund (owner decision 2026-11-02 — it's what the fee agreement and
    # the SOA's service-fee table state). Record that basis BEFORE the carve-out below, so the
    # fee doesn't silently shrink to the rolled amount (which once forced a hand-entered
    # ongoing_fixed workaround to make the tables agree with the fee agreement).
    dest["adviser_fee_basis"] = float(dest.get("balance", 0) or 0)
    # Carve the retention out of the recommended platform (money can't be in two places;
    # this is the same split the holdings table applies: invested = balance - retention).
    dest["balance"] = max(0.0, float(dest.get("balance", 0) or 0) - retained)

    # Residual = the client's CURRENT fund kept open at the retained balance, so it keeps
    # incurring that fund's own admin + investment fees. No ongoing adviser fee sits on
    # the residual — the advice fee (on the full balance, above) is collected via the
    # recommended platform.
    disp = source.get("name") or _resolve_display_name(source, products)
    residual = copy.deepcopy(source)
    residual["balance"] = retained
    residual["adviser_fees"] = {}
    residual.pop("pearl_portfolio", None)
    residual.pop("mda", None)
    residual.pop("activity_fees", None)   # the retained balance isn't being transacted
    residual["display_name"] = f"{disp} — retained for insurance"
    rec["accounts"].append(residual)

    note = {
        "fund": disp,
        "product": source.get("product"),
        "retained": round(retained, 2),
        "floor": cfg["floor"],
    }
    fixed = float((dest.get("adviser_fees") or {}).get("ongoing_fixed", 0) or 0)
    if fixed:
        # A fixed dollar adviser fee on a partial rollover was the old way of topping the fee
        # up to the full-balance figure; with adviser_fee_basis it would now double-count.
        note["adviser_fee_warning"] = (
            f"the recommended account has a fixed ongoing adviser fee of ${fixed:,.2f} on top of "
            f"the percentage, which is now charged on the full balance (${dest['adviser_fee_basis']:,.2f}). "
            "Remove the fixed amount unless it is a genuine separate fee.")
        print("WARNING (partial rollover): " + note["adviser_fee_warning"], file=sys.stderr)
    return scenario, note


def _resolve_display_name(account, products):
    """Human display name for an account's product (for the residual label), without
    raising on an unresolved product — falls back to the raw product key."""
    if "custom_fees" in account:
        return account["custom_fees"].get("name") or account.get("product", "current fund")
    key = account.get("product", "")
    p = products.get(key)
    return p["name"] if p else (key or "current fund")


def calc_scenario(scenario):
    products = load_products()
    scenario, partial_rollover_note = apply_partial_rollover(scenario, products)
    results = []
    for col in scenario["columns"]:
        raw_accounts = col["accounts"]
        included = [a for a in raw_accounts if is_accumulation(a)]
        excluded = [
            {"name": a.get("name") or a.get("product", "Unnamed fund"),
             "product": a.get("product"), "balance": a.get("balance"),
             "account_type": a.get("account_type")}
            for a in raw_accounts if not is_accumulation(a)
        ]
        # Family grouping aggregates linked accounts on the SAME platform only.
        # Excluded (non-Accumulation) accounts never enter grouping or the fee calc.
        by_product = {}
        for a in included:
            key = a.get("product") if "custom_fees" not in a else id(a)
            by_product.setdefault(key, []).append(a["balance"])
        accounts = []
        for a in included:
            key = a.get("product") if "custom_fees" not in a else id(a)
            grouped = sum(by_product[key]) if len(by_product[key]) > 1 else None
            accounts.append(calc_account(a, products, grouped))
        total = sum(a["ongoing_total_pa"] for a in accounts)
        bal = sum(a["balance"] for a in accounts)
        initial = sum(a["adviser"]["initial_one_off"] for a in accounts)
        results.append({
            "label": col["label"], "accounts": accounts, "total_balance": bal,
            "ongoing_total_pa": round(total, 2),
            "ongoing_total_pct": round(total / bal, 6) if bal else 0,
            "initial_adviser_fees": initial,
            "excluded_accounts": excluded,
        })
    base = results[0]
    for col in results[1:]:
        col["delta_vs_first_pa"] = round(col["ongoing_total_pa"] - base["ongoing_total_pa"], 2)
    out = {"client": scenario.get("client", ""), "columns": results}
    if partial_rollover_note:
        # Read back the residual account's computed ongoing cost for the caveat note.
        label = f"{partial_rollover_note['fund']} — retained for insurance"
        residual = next((a for a in results[-1]["accounts"] if a["product"] == label), None)
        if residual:
            partial_rollover_note["fee_pa"] = residual["ongoing_total_pa"]
        out["partial_rollover"] = partial_rollover_note
    return out


def verify_pds_examples(products=None, tol=1.0):
    """Check calc output against the pds_example worked-dollar entry for every product
    that has one. Exits non-zero if any figure is outside `tol` dollars.
    Run via: python calc_fees.py --verify-pds

    This guards against the most common mistake — missing a fee component such as
    the flat $1/week account-keeping fee — by cross-checking against the PDS-published
    worked example at the stated balance and investment option ICR."""
    if products is None:
        products = load_products()
    failures = []
    for key, prod in products.items():
        ex = prod.get("pds_example")
        if not ex:
            continue
        bal = ex["balance"]
        # Build a minimal account using the product defaults + pds example ICR/txn
        account = {
            "product": key,
            "balance": bal,
            "investments": [
                {"name": ex.get("option", "default"),
                 "weight": 1.0,
                 "icr_pct": ex.get("investment_fees_pct", prod.get("default_icr_pct", 0)),
                 "txn_pct": ex.get("transaction_costs_pct", prod.get("default_txn_pct", 0))}
            ],
            "adviser_fees": {"ongoing_pct": 0, "ongoing_fixed": 0, "initial": 0},
        }
        # Derive icr/txn from the expected dollar amounts when % not stored directly
        if "investment_fees_pct" not in ex and bal:
            account["investments"][0]["icr_pct"] = ex["investment_fees_pa"] / bal
        if "transaction_costs_pct" not in ex and bal:
            account["investments"][0]["txn_pct"] = ex["transaction_costs_pa"] / bal
        result = calc_account(account, products)
        checks = [
            ("admin",       result["administration"]["total"], ex["admin_fees_pa"]),
            ("investment",  result["investment"]["icr_fee"],    ex["investment_fees_pa"]),
            ("transaction", result["investment"]["transaction_costs"], ex["transaction_costs_pa"]),
        ]
        for label, got, want in checks:
            diff = abs(got - want)
            status = "OK" if diff <= tol else "FAIL"
            print(f"  [{status}] {key} {label}: calc ${got:,.2f}  PDS ${want:,.2f}  diff ${diff:,.2f}")
            if status == "FAIL":
                failures.append(f"{key} {label}: calc ${got:,.2f} vs PDS ${want:,.2f}")
        # Check total (admin + investment + txn)
        calc_total = result["administration"]["total"] + result["investment"]["icr_fee"] + result["investment"]["transaction_costs"]
        want_total = ex.get("total_fees_pa", ex["admin_fees_pa"] + ex["investment_fees_pa"] + ex["transaction_costs_pa"])
        diff = abs(calc_total - want_total)
        status = "OK" if diff <= tol else "FAIL"
        print(f"  [{status}] {key} TOTAL:      calc ${calc_total:,.2f}  PDS ${want_total:,.2f}  diff ${diff:,.2f}")
        if status == "FAIL":
            failures.append(f"{key} TOTAL: calc ${calc_total:,.2f} vs PDS ${want_total:,.2f}")
    if failures:
        print(f"\n{len(failures)} FAILURE(S):")
        for f in failures:
            print(f"  {f}")
        sys.exit(1)
    else:
        count = sum(1 for p in products.values() if p.get("pds_example"))
        print(f"\nAll {count} PDS example(s) match within ${tol:.2f} tolerance.")


def main():
    if "--verify-pds" in sys.argv:
        print("Verifying calc output against PDS worked-dollar examples...\n")
        verify_pds_examples()
        return
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        sys.stderr.write(
            "Usage: calc_fees.py <scenario.json> [--json] [--verify-pds]\n"
            "  scenario.json: the scenario file built in Step 3 (see "
            "references/scenario-schema.md)\n"
            "  --json: print the full breakdown as JSON instead of the "
            "human-readable summary\n"
            "  --verify-pds: run the built-in PDS worked-example verification "
            "instead of calculating a scenario\n")
        sys.exit(2)
    scenario = json.loads(Path(args[0]).read_text())
    out = calc_scenario(scenario)
    if "--json" in sys.argv:
        print(json.dumps(out, indent=2))
        return
    for col in out["columns"]:
        print(f"\n=== {col['label']} (balance ${col['total_balance']:,.0f}) ===")
        for ex in col.get("excluded_accounts", []):
            bal = f"${ex['balance']:,.0f}" if ex.get("balance") else "balance n/a"
            print(f"  [EXCLUDED — not Accumulation] {ex['name']} — {bal}"
                  f"  (account_type: {ex.get('account_type') or '?'}); fees not calculated")
        for a in col["accounts"]:
            print(f"  {a['product']} — ${a['balance']:,.0f}  [fees as at {a['data_as_at']}; verified: {a['verified']}]")
            ad = a["administration"]
            print(f"    Administration: ${ad['total']:,.2f}  (tiered ${ad['tiered_admin']:,.2f}"
                  f" + fixed ${ad['fixed_account_fee']:,.2f} + expense recovery ${ad['expense_recovery']:,.2f})")
            iv = a["investment"]
            print(f"    Investment: ${iv['icr_fee']:,.2f} (ICR {iv['effective_icr_pct']*100:.2f}%)"
                  f"  + transaction costs ${iv['transaction_costs']:,.2f}"
                  + (f"  [{iv['note']}]" if iv["note"] else ""))
            print(f"    Adviser ongoing: ${a['adviser']['ongoing']:,.2f}"
                  + (f"  (initial one-off ${a['adviser']['initial_one_off']:,.2f})" if a['adviser']['initial_one_off'] else ""))
            print(f"    TOTAL ongoing: ${a['ongoing_total_pa']:,.2f}  ({a['ongoing_total_pct']*100:.2f}% p.a.)")
        print(f"  COLUMN TOTAL: ${col['ongoing_total_pa']:,.2f} p.a. ({col['ongoing_total_pct']*100:.2f}%)")
        if "delta_vs_first_pa" in col:
            d = col["delta_vs_first_pa"]
            print(f"  vs first column: {'+' if d >= 0 else '−'}${abs(d):,.2f} p.a.")
    pr = out.get("partial_rollover")
    if pr:
        fee = pr.get("fee_pa")
        fee_txt = f", incurring ${fee:,.2f} p.a. in that fund" if fee is not None else ""
        print(f"\nPartial rollover: ${pr['retained']:,.2f} retained in {pr['fund']} to "
              f"preserve insurance cover{fee_txt} (included in the recommended column).")


if __name__ == "__main__":
    main()
