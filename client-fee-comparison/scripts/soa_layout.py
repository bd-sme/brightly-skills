#!/usr/bin/env python3
"""Shared row model for the SOA-style Current vs Recommended fee comparison.

Both build_workbook.py (Excel) and build_comparison_doc.py (Word) render from
the structure this module produces, so the two deliverables stay identical in
layout — matching the fee-comparison tables in a Brightday Statement of Advice
(Status / Product / Balance header, then Transaction Fees, Ongoing Fees, an
optional MDA section, a Total, and the ongoing adviser service fee shown
separately).

A cell value is one of:
  * ("money", dollars, pct)   -> "$1,234.56 (0.35%)"   (pct None -> "$1,234.56")
  * ("text", string)          -> printed as-is (e.g. product name, "Service Not Provided")
"""

NOT_PROVIDED = ("text", "Service Not Provided")


def _money(dollars, pct=None):
    return ("money", round(dollars, 2), pct)


def _col_agg(col):
    """Aggregate the per-account fee lines across all accounts in a column."""
    accts = col["accounts"]
    bal = col["total_balance"] or 0

    def s(fn):
        return round(sum(fn(a) for a in accts), 2)

    brokerage = s(lambda a: a["transaction_activity"]["brokerage"])
    switch = s(lambda a: a["transaction_activity"]["switch"])
    buysell = s(lambda a: a["transaction_activity"]["buysell"])
    txn_sub = round(brokerage + switch + buysell, 2)

    inv = s(lambda a: a["investment"]["icr_fee"])
    tiered = s(lambda a: a["administration"]["tiered_admin"])
    flat = s(lambda a: a["administration"]["fixed_account_fee"])
    exp = s(lambda a: a["administration"]["expense_recovery"])
    cash = s(lambda a: a["administration"]["cash_margin"])
    ongoing_sub = round(inv + tiered + flat + exp + cash, 2)

    has_mda = any(a["mda"] for a in accts)
    mda_admin = s(lambda a: a["mda"]["admin"] if a["mda"] else 0)
    mda_provider = s(lambda a: a["mda"]["provider"] if a["mda"] else 0)
    mda_mgmt = s(lambda a: a["mda"]["management"] if a["mda"] else 0)
    mda_total = round(mda_admin + mda_provider + mda_mgmt, 2)

    total = round(ongoing_sub + mda_total, 2)
    adviser = s(lambda a: a["adviser"]["ongoing"])
    adviser_initial = s(lambda a: a["adviser"]["initial_one_off"])
    # The balance the adviser fee is charged on: the full advised balance on a partial
    # rollover (calc_fees.adviser_fees "basis"), else the account balance. Only accounts
    # that carry an adviser fee count, so the retained fund doesn't add its balance twice.
    adviser_basis = round(sum(a["adviser"].get("basis", a.get("balance", 0)) or 0
                              for a in accts if a["adviser"]["ongoing"]), 2)
    product = " + ".join(dict.fromkeys(a["product"] for a in accts))

    return dict(bal=bal, product=product, brokerage=brokerage, switch=switch,
                buysell=buysell, txn_sub=txn_sub, inv=inv, tiered=tiered,
                flat=flat, exp=exp, cash=cash, ongoing_sub=ongoing_sub,
                has_mda=has_mda, mda_admin=mda_admin, mda_provider=mda_provider,
                mda_mgmt=mda_mgmt, mda_total=mda_total, total=total,
                adviser=adviser, adviser_initial=adviser_initial,
                adviser_basis=adviser_basis or bal)


def build_model(scenario_result):
    """Turn calc_fees.calc_scenario() output into a list of display rows.

    Returns {"columns": [status,...], "sub": [product,...], "rows": [...]}.
    Each row is {"label", "kind", "cells": [cell,...]} where kind is one of
    header (section), line, flat (line shown as $ only), subtotal, total, adviser.

    A scenario column holding more than one account (e.g. a partial rollover's
    retained residual alongside the recommended platform) is split into one
    display sub-column PER ACCOUNT, plus a trailing "Total" sub-column
    aggregating them — so the client sees exactly how much goes to the
    recommended platform vs. the fund being kept open, not just a single
    merged figure with the split only explained in a footnote (2026-09-15).
    A single-account column is unaffected (identical output to before).
    """
    cols = scenario_result["columns"]
    n_top = len(cols)

    aggs, statuses, products = [], [], []
    for i, col in enumerate(cols):
        status = "Amount" if n_top == 1 else ("Current" if i == 0 else "Recommended")
        accts = col["accounts"]
        if len(accts) <= 1:
            a = _col_agg(col)
            aggs.append(a); statuses.append(status); products.append(a["product"])
            continue
        for acct in accts:
            a = _col_agg({"accounts": [acct], "total_balance": acct.get("balance", 0)})
            aggs.append(a); statuses.append(status); products.append(a["product"])
        total_a = _col_agg(col)
        total_a["product"] = "Total"
        aggs.append(total_a); statuses.append(status); products.append("Total")

    balances = [_money(a["bal"]) for a in aggs]
    n = len(aggs)

    any_cash = any(a["cash"] for a in aggs)
    any_mda = any(a["has_mda"] for a in aggs)
    rows = []

    def add(label, kind, cellfn):
        rows.append({"label": label, "kind": kind, "cells": [cellfn(a) for a in aggs]})

    def pct(x, a):
        return (x / a["bal"]) if a["bal"] else 0

    # --- Transaction Fees (contingent — excluded from Total) ---
    rows.append({"label": "Transaction Fees", "kind": "header", "cells": [None] * n})
    add("Brokerage", "line", lambda a: _money(a["brokerage"], pct(a["brokerage"], a)))
    add("Switch Fees", "flat", lambda a: _money(a["switch"]))
    add("Buy/Sell Fees", "line", lambda a: _money(a["buysell"], pct(a["buysell"], a)))
    add("Subtotal", "subtotal", lambda a: _money(a["txn_sub"]))

    # --- Ongoing Fees ---
    rows.append({"label": "Ongoing Fees", "kind": "header", "cells": [None] * n})
    add("Investment Fee", "line", lambda a: _money(a["inv"], pct(a["inv"], a)))
    add("Sliding Admin Fee", "line", lambda a: _money(a["tiered"], pct(a["tiered"], a)))
    add("Admin Fee (Flat)", "flat", lambda a: _money(a["flat"]))
    add("Expense Recovery Fee (Floating)", "line", lambda a: _money(a["exp"], pct(a["exp"], a)))
    if any_cash:
        add("Cash Management Fee", "line", lambda a: _money(a["cash"], pct(a["cash"], a)))
    add("Sub-Total", "subtotal", lambda a: _money(a["ongoing_sub"], pct(a["ongoing_sub"], a)))

    # --- Managed account / MDA (included in Total) ---
    if any_mda:
        rows.append({"label": "Managed Account (MDA)", "kind": "header", "cells": [None] * n})
        add("MDA Administration Fee", "flat",
            lambda a: _money(a["mda_admin"]) if a["has_mda"] else NOT_PROVIDED)
        add("MDA Provider Fee", "line",
            lambda a: _money(a["mda_provider"], pct(a["mda_provider"], a)) if a["has_mda"] else NOT_PROVIDED)
        add("MDA Management Fee", "line",
            lambda a: _money(a["mda_mgmt"], pct(a["mda_mgmt"], a)) if a["has_mda"] else NOT_PROVIDED)

    # --- Total (product ongoing cost) ---
    add("Total (ongoing product cost)", "total", lambda a: _money(a["total"], pct(a["total"], a)))

    # --- Adviser service fee, shown separately ---
    rows.append({"label": "", "kind": "blank", "cells": [None] * n})
    # Percentage against the balance the fee is charged on (adviser_basis), so a partial
    # rollover shows the agreed rate (e.g. 1.10%) rather than fee ÷ the rolled amount.
    add("Ongoing Adviser Service Fee", "adviser",
        lambda a: _money(a["adviser"], (a["adviser"] / a["adviser_basis"]) if a["adviser_basis"] else 0))
    if any(a["adviser_initial"] for a in aggs):
        add("Initial Adviser Fee (one-off)", "flat", lambda a: _money(a["adviser_initial"]))

    return {"columns": statuses, "sub": products, "balances": balances, "rows": rows}


def fmt_cell(cell, pct_dp=2):
    """Render a cell to a display string."""
    if cell is None:
        return ""
    if cell[0] == "text":
        return cell[1]
    _, dollars, p = cell
    s = f"${dollars:,.2f}"
    if p is not None:
        s += f" ({p * 100:.{pct_dp}f}%)"
    return s
