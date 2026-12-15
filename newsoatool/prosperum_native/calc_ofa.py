"""Ongoing fee arrangement (OFA) renewal letter: fee table, consent dates, signature block.

Spec: Prosperum Template Specs/ofa_feeconsent_spec.md sections 2.4-2.9. The 2026 letters had stale years in the
consent dates, a monthly x 12 that did not equal the annual fee, flat fees with no amount, percentage fees shown
as if fixed, one shared date line for joint clients, and a printed '+ 150 days' working note. Each is computed or
guarded here instead. Legal basis (Banyan compliance to confirm section numbers): Corporations Act Pt 7.7A Div 3
as amended by the DBFO Act 2024 - annual renewal consent, renewal period ends 150 days after the anniversary day.
"""
from datetime import date, timedelta

from calc import Blocked, clean_label, long_date, money

PERIODS = {"monthly": 12, "quarterly": 4, "half-yearly": 2, "annually": 1}
RENEWAL_DAYS = 150


def _d(v):
    return date.fromisoformat(v[:10]) if isinstance(v, str) else v


def fee_parts(fees, people):
    """fees: [{"person", "product", "account_number", "structure": "flat"|"percent", "frequency",
               flat: "annual" (and optional "per_period" to check) | percent: "rate_pct", "balance"}]
    people: signatories in order (client 1, client 2) - table person order must match the signature order."""
    if not fees:
        raise Blocked("an OFA needs at least one fee line")
    unknown = {f["person"] for f in fees} - set(people)
    if unknown:
        raise Blocked(f"fee lines for people who are not signatories: {sorted(unknown)}")
    rows, kinds, total, estimates = [], [], 0.0, False
    for person in people:
        mine = [f for f in fees if f["person"] == person]
        if not mine:
            continue
        rows.append([f"{person} (Next 12 months)", "", "", "", ""]); kinds.append("group1")
        for f in mine:
            freq = str(f.get("frequency", "Monthly")).lower()
            if freq not in PERIODS:
                raise Blocked(f"fee frequency must be one of {list(PERIODS)}, got {f.get('frequency')!r}")
            n = PERIODS[freq]
            if f["structure"] == "flat":
                annual = round(float(f["annual"]), 2)
                per = round(annual / n, 2)
                if "per_period" in f and abs(float(f["per_period"]) * n - annual) > 0.12:
                    raise Blocked(f"{f['product']}: {money(f['per_period'])} x {n} does not equal {money(annual)} p.a.")
                struct, star = f"Flat fee of {money(annual)} p.a.", ""
            elif f["structure"] == "percent":
                rate = float(f["rate_pct"])
                annual = round(float(f["balance"]) * rate / 100, 2)
                per = round(annual / n, 2)
                struct, star, estimates = f"{rate:.2f}% of balance", "*", True
            else:
                raise Blocked(f"fee structure must be 'flat' or 'percent', got {f['structure']!r}")
            acct = clean_label(f["product"]) + (f" Account No. {f['account_number']}" if f.get("account_number") else "")
            rows.append([acct, struct, freq.capitalize(), money(per) + star, money(annual) + star]); kinds.append("row")
            total += annual
    rows.append(["Total Annual Adviser Service Fee", "", "", "", money(round(total, 2)) + ("*" if estimates else "")])
    kinds.append("grand")
    table = ("table", ["Account", "Fee Structure", "Frequency", "Adviser Service Fee", "Annualised"], rows, kinds,
             ["left", "left", "left", "right", "right"], [5.4, 3.8, 2.2, 3.2, 3.4])
    return [table], round(total, 2), estimates


def consent_dates(anniversary, letter_date):
    a, ld = _d(anniversary), _d(letter_date)
    nxt = a.replace(year=a.year + 1)
    deadline = a + timedelta(days=RENEWAL_DAYS)
    if ld > deadline:
        raise Blocked(f"letter date {long_date(ld)} is after the renewal deadline {long_date(deadline)}: "
                      "the arrangement has already terminated, so it cannot be renewed with this letter")
    if nxt <= ld:
        raise Blocked("the next anniversary day must be after the letter date (check the anniversary year)")
    return {"AnniversaryDate": long_date(a), "RenewalDeadline": long_date(deadline),
            "NextAnniversaryDate": long_date(nxt), "NextRenewalDeadline": long_date(nxt + timedelta(days=RENEWAL_DAYS)),
            "PeriodEndDate": long_date(nxt - timedelta(days=1))}


def signature_parts(signatories):
    """One column per signatory, each with its own Signed / Name / Date lines (spec 2.8, G1)."""
    head = [""] + ["Client" if len(signatories) == 1 else f"Client {i}" for i in range(1, len(signatories) + 1)]
    rows = [["Signed"] + ["\n\n______________________________"] * len(signatories),
            ["Name"] + list(signatories),
            ["Date"] + ["____ / ____ / ________"] * len(signatories)]
    n = len(signatories)
    return [("table", head, rows, ["row"] * 3, ["left"] * (n + 1), [2.4] + [15.6 / n] * n)]
