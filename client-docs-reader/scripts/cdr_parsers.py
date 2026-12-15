#!/opt/homebrew/bin/python3
"""
cdr_parsers.py -- per-document-type parsers for client-docs-reader.

Each parser takes the list of page texts and returns a dict of facts. Rules:
  * a field the parser cannot find is None (never guessed);
  * every parser adds `source_pages` where a figure came from;
  * parsers that cannot be sure add to `notes` for the exceptions list;
  * for variable-layout documents (super, insurance, valuation...) the parser returns
    `candidates` (labelled lines with amounts) for the agent to read, not final values.
Transactions are returned under `_txns` (in memory only; the caller summarises then drops them).
"""
import calendar
import datetime
import re

from cdr_lib import (clean_desc, find, iso, mask_id, money_after, parse_date, to_num)

_TOK = re.compile(r"(?<![\d.,])-?\$?\d{1,3}(?:,\d{3})*\.\d{2}(?!\d)")
_MONTHS = {m.lower(): i for i, m in enumerate(calendar.month_abbr) if m}
_MONTHS.update({m.lower(): i for i, m in enumerate(calendar.month_name) if m})


# ----------------------------------------------------------------------------- bank / offset / loan statements

_BANK_SKIP = re.compile(
    r"^(Electronic Statement|Rocket Statement|Westpac Choice|TRANSACTIONS|YOUR HOME LOAN TRANSACTIONS|"
    r"Please check all entries|DATE\s+TRANSACTION|Rocket Repay Home Loan|Westpac Banking Corporation|"
    r"Statement (No|Period)|Page \d+ of|MORE INFORMATION|CONVENIENCE AT)", re.I)


def parse_dated_ledger(pages):
    """Westpac-style ledger (dd/mm/yy  description  debit|credit  balance). Debit vs credit is
    decided from the running balance, which is robust to the PDF's column layout."""
    recs, cur = [], None
    for t in pages:
        for line in t.split("\n"):
            m = re.match(r"^(\d{2}/\d{2}/\d{2})\s+(.*)$", line.strip())
            if m:
                cur = {"date": m.group(1), "text": m.group(2)}
                recs.append(cur)
            elif cur is not None and line.strip() and not _BANK_SKIP.match(line.strip()):
                cur["text"] += " " + line.strip()
            elif cur is not None and _BANK_SKIP.match(line.strip()):
                cur = None  # header/footer ends a record; next page's rows restart it
    txns, prev, mismatches, opening, closing = [], None, 0, None, None
    for r in recs:
        txt = r["text"]
        toks = [(m.group(0), to_num(m.group(0))) for m in _TOK.finditer(txt)]
        d = datetime.datetime.strptime(r["date"], "%d/%m/%y").date()
        if re.search(r"STATEMENT OPENING BALANCE", txt, re.I):
            opening = toks[-1][1] if toks else None
            prev = opening
            continue
        if re.search(r"CLOSING BALANCE", txt, re.I):
            closing = toks[-1][1] if toks else None
            continue
        if not toks:
            continue
        bal = toks[-1][1]
        amt = toks[-2][1] if len(toks) >= 2 else None
        desc = _TOK.sub("", txt).strip()
        if prev is not None:
            delta = round(bal - prev, 2)
            if amt is None:
                amt = abs(delta)
            if abs(abs(delta) - abs(amt)) > 0.02:
                mismatches += 1
                credit = None
            else:
                credit = delta > 0
        else:
            credit = None
        if credit is None:
            credit = bool(re.search(r"deposit|credit|interest paid|refund", desc, re.I)) and not re.search(r"withdrawal|debit", desc, re.I)
        txns.append({"date": d, "desc": desc, "amount": abs(amt or 0.0), "credit": credit})
        prev = bal
    return txns, opening, closing, mismatches


def _stmt_period(pages):
    for t in pages[:2]:
        m = re.search(r"Statement Period\s*\n?\s*(\d{1,2} \w+ \d{4})\s*-\s*(\d{1,2} \w+ \d{4})", t)
        if m:
            return parse_date(m.group(1)), parse_date(m.group(2))
    m = re.match(r"\s*(\d{1,2} \w+ \d{4})\s*-\s*(\d{1,2} \w+ \d{4})", pages[0] if pages else "")
    if m:
        return parse_date(m.group(1)), parse_date(m.group(2))
    return None, None


def _acct_name_holders(pages):
    t = "\n".join(pages[:1])
    m = re.search(r"Account Name\s*\n(.*?)\n(?:Customer ID|Customer Number)", t, re.S)
    return re.sub(r"\s+", " ", re.sub(r"\b\d{4}\s?\d{4}\b", "", m.group(1))).strip() if m else None


_CBA_TX = re.compile(r"^(\d{1,2} [A-Z][a-z]{2} \d{4}) (.+?) (-?\$[\d,]+\.\d{2}) (-?\$[\d,]+\.\d{2})$")
_CBA_NOISE = re.compile(
    r"^(Account Number|Page \d+ of \d+|Date Transaction details|Created \d|While this letter|we.{1,2}re not responsible|"
    r"Card xx\d|Value Date:|Any pending transactions|cleared\.|If you have questions|Kind regards|The CommBank Team)", re.I)


def is_commbank_summary(pages):
    """CommBank NetBank 'Transaction Summary' (a letter listing transactions, not an issued statement)."""
    head = pages[0] if pages else ""
    return (any("Transaction Summary v" in t for t in pages[:1] + pages[-1:])
            or bool(re.search(r"list of transactions from \d{2}/\d{2}/\d{2}\s*-\s*\d{2}/\d{2}/\d{2}", head)))


def parse_commbank_summary(pages):
    """Lines read 'd Mon yyyy  description  -$amount  $balance'; the amount is signed. Following lines
    are either print furniture (card number, value date, page footer) or part of the description
    (a transfer reference). Order is checked against the running balance in both directions."""
    recs, cur = [], None
    for t in pages:
        for line in t.split("\n"):
            s = line.strip()
            m = _CBA_TX.match(s)
            if m:
                cur = {"date": datetime.datetime.strptime(m.group(1), "%d %b %Y").date(), "desc": m.group(2),
                       "amt": to_num(m.group(3)), "bal": to_num(m.group(4))}
                recs.append(cur)
            elif cur is not None and s and not _CBA_NOISE.match(s):
                cur["desc"] += " " + s
    notes = []
    if not recs:
        notes.append("No transactions parsed: read the extracted text instead.")
    fwd = sum(1 for a, b in zip(recs, recs[1:]) if abs(round(a["bal"] + b["amt"] - b["bal"], 2)) > 0.01)
    rev = sum(1 for a, b in zip(recs, recs[1:]) if abs(round(b["bal"] + a["amt"] - a["bal"], 2)) > 0.01)
    if rev < fwd:  # listed newest first: put it in date order
        recs.reverse()
        fwd = rev
    if recs and fwd:
        notes.append("%d transaction(s) did not fit the running balance: check before relying on the budget." % fwd)
    per, _ = find(pages[:1], r"transactions from (\d{2}/\d{2}/\d{2}\s*-\s*\d{2}/\d{2}/\d{2})", flags=0)
    if per:
        a, b = [x.strip() for x in per.split("-")]
        ps, pe = datetime.datetime.strptime(a, "%d/%m/%y").date(), datetime.datetime.strptime(b, "%d/%m/%y").date()
    else:
        ps, pe = (recs[0]["date"], recs[-1]["date"]) if recs else (None, None)
    acct, _ = find(pages[:1], r"^Account number\s+(\d[\d ]*\d)\s*$", flags=re.M)
    holder, _ = find(pages[:1], r"^Account name\s+(.+?)\s*$", flags=re.M)
    return {
        "institution": "Commonwealth Bank", "layout": "CommBank Transaction Summary",
        "account_holders": holder,
        "account_masked": mask_id(acct.replace(" ", "")) if acct else None,
        "period_start": iso(ps), "period_end": iso(pe),
        "opening_balance": round(recs[0]["bal"] - recs[0]["amt"], 2) if recs else None,
        "closing_balance": recs[-1]["bal"] if recs else None,
        "total_credits": round(sum(r["amt"] for r in recs if r["amt"] > 0), 2) if recs else None,
        "total_debits": round(-sum(r["amt"] for r in recs if r["amt"] < 0), 2) if recs else None,
        "reconciliation": {"credits_ok": None, "debits_ok": None, "running_balance_breaks": fwd if recs else None},
        "notes": notes,
        "_txns": [{"date": r["date"], "desc": r["desc"], "amount": abs(r["amt"]), "credit": r["amt"] > 0} for r in recs],
    }


def parse_bank_statement(pages):
    if is_commbank_summary(pages):
        return parse_commbank_summary(pages)
    txns, opening, closing, mism = parse_dated_ledger(pages)
    ps, pe = _stmt_period(pages)
    if not ps and txns:
        ps, pe = txns[0]["date"], txns[-1]["date"]
    tot_c, _ = money_after(pages, r"Total Credits")
    tot_d, _ = money_after(pages, r"Total Debits")
    op_s, _ = money_after(pages, r"Opening Balance")
    cl_s, pg = money_after(pages, r"Closing Balance")
    acct, _ = find(pages, r"BSB\s+Account Number\s*\n\s*(\d{3}-\d{3}\s+\d+)")
    notes = []
    calc_c = round(sum(x["amount"] for x in txns if x["credit"]), 2)
    calc_d = round(sum(x["amount"] for x in txns if not x["credit"]), 2)
    rec = {"credits_ok": None, "debits_ok": None}
    if tot_c is not None:
        rec["credits_ok"] = abs(calc_c - tot_c) < 1.0
        rec["debits_ok"] = tot_d is not None and abs(calc_d - tot_d) < 1.0
        if not (rec["credits_ok"] and rec["debits_ok"]):
            notes.append("Parsed transactions do not reconcile to the statement totals "
                         "(parsed credits %.2f vs %.2f; debits %.2f vs %.2f): check before relying on the budget." % (calc_c, tot_c, calc_d, tot_d or 0))
    if mism:
        notes.append("%d transaction(s) did not fit the running balance (direction guessed from wording)." % mism)
    if not txns:
        notes.append("No transactions parsed: read the extracted text instead.")
    return {
        "institution": "Westpac" if any("Westpac" in t for t in pages[:1]) else None,
        "account_holders": _acct_name_holders(pages),
        "account_masked": mask_id(acct) if acct else None,
        "period_start": iso(ps), "period_end": iso(pe),
        "opening_balance": opening if opening is not None else op_s,
        "closing_balance": closing if closing is not None else cl_s,
        "total_credits": tot_c, "total_debits": tot_d,
        "reconciliation": rec, "notes": notes, "_txns": txns,
    }


def parse_home_loan(pages):
    ps, pe = _stmt_period(pages)
    bal, pg = find(pages, r"Home Loan\s+(-?\$[\d,]+\.\d{2})")
    arrears, _ = find(pages, r"Arrears\S*\s*\n?.*?Home Loan\s+-?\$[\d,]+\.\d{2}\s+\$[\d,]+\.\d{2}\s+(-?\$[\d,]+\.\d{2})")
    repay, _ = find(pages, r"Scheduled Repayment[^$]*(\$[\d,]+\.\d{2})")
    interest, _ = find(pages, r"Interest charged on:\s*\n?\s*Home Loan Account\s+(\$[\d,]+\.\d{2})")
    expiry, _ = find(pages, r"Loan Expiry Date\S*\s+(\d{1,2} \w+ \d{4})")
    rtype, _ = find(pages, r"Repayment Type\s*\d?\s*([A-Za-z ]+?)\s*\n")
    offsets, _ = find(pages, r"Offset Accounts linked to your home loan[^:]*:\s*(\d+)")
    acct, _ = find(pages, r"Account No\.?\s*([\d\- ]+\d)")
    holders = _acct_name_holders(pages)
    if not holders:
        holders, _ = find(pages, r"^((?:MR|MRS|MISS|MS|DR)\s.+?)\s+[A-Z]+,\s[A-Z]+\s+\d{4}\s?\d{4}\s*$", flags=re.M)
    txns, opening, closing, mism = parse_dated_ledger(pages)
    fees = round(sum(x["amount"] for x in txns if re.search(r"package fee|account fee|annual fee", x["desc"], re.I)), 2)
    notes = []
    balance = to_num(bal)
    ar = to_num(arrears)
    if ar and abs(ar) > 0:
        notes.append("Statement shows arrears of %s at period end: confirm with the client whether this is a timing difference or a missed payment." % arrears)
    if any(re.search(r"DIRECT DEBIT RETURNED|DISHONOUR", x["desc"], re.I) for x in txns):
        notes.append("Returned/dishonoured direct debit(s) in this period: raise with the client.")
    implied = None
    i = to_num(interest)
    if ps and pe and i and balance:
        days = (pe - ps).days or 1
        implied = round(i / abs(balance) * 365 / days * 100, 2)
        if 3.0 <= implied <= 9.0:
            notes.append("Interest rate is not printed on the statement; implied rate %.2f%% is indicative only (interest is charged on the balance net of offset)." % implied)
        else:
            notes.append("Implied interest rate (%.2f%%) is outside a believable range: the statement may cover a different period to the one printed, so it is not used." % implied)
            implied = None
    return {
        "lender": "Westpac" if any("Westpac" in t for t in pages[:1]) else None,
        "account_masked": mask_id(acct) if acct else None, "account_holders": holders,
        "period_start": iso(ps), "period_end": iso(pe),
        "balance_owing": abs(balance) if balance is not None else None,
        "arrears": ar, "scheduled_repayment": to_num(repay), "interest_charged_in_period": i,
        "implied_rate_pct_indicative": implied, "repayment_type": rtype.strip() if rtype else None,
        "loan_expiry": iso(parse_date(expiry)), "linked_offset_accounts": int(offsets) if offsets else None,
        "package_fees_in_period": fees or None, "notes": notes, "source_pages": [pg] if pg else [],
    }


# ----------------------------------------------------------------------------- credit card (web print)

def parse_credit_card(pages):
    t = "\n".join(pages)
    ps = pe = None
    m = re.search(r"Statement period\s+(\d{2}/\d{2}/\d{4})\s*-\s*(\d{2}/\d{2}/\d{4})", t)
    if m:
        ps, pe = parse_date(m.group(1)), parse_date(m.group(2))
    card, _ = find(pages, r"(\d{4}\s?\d{2}[x\d]{2}\s?[x\d]{4}\s?\d{4})")
    limit, _ = find(pages, r"Credit limit.*?\+?(\$[\d,]+\.\d{2})")
    m_open = re.search(r"Opening Balance\s+Minimum Payment\s*\n\s*([+\-]?\$[\d,]+\.\d{2})\s+([+\-]?\$[\d,]+\.\d{2})", t)
    m_close = re.search(r"Closing Balance\s+Amount Due Now\s*\n\s*([+\-]?\$[\d,]+\.\d{2})\s+([+\-]?\$[\d,]+\.\d{2})", t)
    closing = m_close.group(1) if m_close else None
    minpay = m_open.group(2) if m_open else None
    due, _ = find(pages, r"Due Date\s*\n?.*?(\d{2}/\d{2}/\d{4})")
    txns, month_year = [], None
    lines = [l.strip() for l in t.split("\n")]
    for i, line in enumerate(lines):
        mh = re.match(r"^(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})$", line)
        if mh:
            month_year = (_MONTHS[mh.group(1).lower()], int(mh.group(2)))
            continue
        m = re.match(r"^(\d{1,2})\s+([A-Z]{3})\s+(.*?)\s*(\d{4})\s+\$([\d,]+\.\d{2})(?:\s+\$([\d,]+\.\d{2}))?$", line)
        if not m:
            m2 = re.match(r"^(\d{1,2})\s+([A-Z]{3})\s+(\d{4})\s+\$([\d,]+\.\d{2})$", line)
            if not m2:
                continue
            day, mon, desc, amt = m2.group(1), m2.group(2), "", m2.group(4)
            prev = lines[i - 1] if i > 0 else ""
            nxt = lines[i + 1] if i + 1 < len(lines) else ""
            desc = prev
            if nxt and not re.match(r"^(\d{1,2} [A-Z]{3}|Date|Important|https|\d{2}/\d{2}/\d{4})", nxt):
                desc += " " + nxt
        else:
            day, mon, desc, amt = m.group(1), m.group(2), m.group(3), m.group(5)
        mi = _MONTHS.get(mon.lower())
        yr = month_year[1] if month_year else (pe.year if pe else None)
        if mi and yr:
            if pe and not month_year and mi > pe.month:
                yr -= 1
            d = datetime.date(yr, mi, min(int(day), calendar.monthrange(yr, mi)[1]))
        else:
            continue
        pay = bool(re.search(r"PAYMENT\s*-?\s*THANK|REFUND|CREDIT VOUCHER", desc, re.I))
        txns.append({"date": d, "desc": desc.strip(), "amount": to_num(amt), "credit": pay})
    notes = []
    if re.search(r"current incomplete statement period|do not constitute the card", t, re.I):
        notes.append("This is a web print of the account (not the issued statement); balances shown as printed.")
    if not txns:
        notes.append("No card transactions parsed: read the extracted text instead.")
    return {
        "institution": "ANZ" if "ANZ" in t else None, "card_masked": card,
        "period_start": iso(ps), "period_end": iso(pe), "credit_limit": to_num(limit),
        "closing_balance_as_printed": to_num(closing), "due_date": iso(parse_date(due)),
        "minimum_payment": to_num(minpay), "notes": notes, "_txns": txns,
    }


# ----------------------------------------------------------------------------- payslip

def _pair(pages, label):
    """'Label  current  ytd' -> (current, ytd)."""
    v, pg = find(pages, r"^\s*" + label + r"\s+(-?[\d,]+\.\d{2})(?:\s+(-?[\d,]+\.\d{2}))?", flags=re.I | re.M, group=0)
    if not v:
        return None, None, None
    nums = re.findall(r"-?[\d,]+\.\d{2}", v)
    return to_num(nums[0]), (to_num(nums[1]) if len(nums) > 1 else None), pg


def parse_payslip(pages):
    pd, _ = find(pages, r"Pay Date:?\s*(\d{2}/\d{2}/\d{4})")
    pp_a, _ = find(pages, r"Pay Period:?\s*(\d{2}/\d{2}/\d{4})")
    pp_b, _ = find(pages, r"Pay Period:?\s*\d{2}/\d{2}/\d{4}\s*(?:To|-)\s*(\d{2}/\d{2}/\d{4})")
    gross, gytd, pg = _pair(pages, r"Gross")
    tax, tytd, _ = _pair(pages, r"Tax")
    net, nytd, _ = _pair(pages, r"Net Pay")
    taxable, _, _ = _pair(pages, r"Taxable")
    annual, _ = find(pages, r"Annual Salary[^\d]*([\d,]+\.\d{2})")
    emp, _ = find(pages, r"(?:Official Copy of\s+)?([A-Z][A-Za-z0-9 &]+(?:Pty Ltd|Limited|Ltd))")
    abn, _ = find(pages, r"ABN\s*([\d ]{11,14})")
    title, _ = find(pages, r"Position Title:?\s*([^\n\d]+)")
    sup = re.findall(r"^\s*([A-Za-z][A-Za-z0-9 &()\-]*?(?:Super|Superannuation|Trust)[A-Za-z0-9 &()\-]*?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})", "\n".join(pages), re.M)
    sup = [{"label": a.strip(), "this_pay": to_num(b), "ytd": to_num(c)} for a, b, c in sup if to_num(b)]
    split = re.findall(r"(Second Bank|Bank \d|Split)[^\n$]*\$?\s*([\d,]+\.\d{2})", "\n".join(pages), re.I)
    notes = []
    if gross is not None and tax is not None and net is not None:
        gap = round(gross - tax - net, 2)
        if abs(gap) > 0.02 * gross:
            notes.append("Net pay (%.2f) is %.2f lower than gross less tax: other deductions or a split deposit "
                         "(%s). The rest appears to be paid to another account: confirm where the full pay lands."
                         % (net, gap, "; ".join("%s %s" % (a, b) for a, b in split) or "see payslip"))
    return {
        "employer": emp.strip() if emp else None, "employer_abn": abn.strip() if abn else None,
        "position": title.strip() if title else None, "pay_date": iso(parse_date(pd)),
        "period_start": iso(parse_date(pp_a)), "period_end": iso(parse_date(pp_b)),
        "annual_salary": to_num(annual), "gross_this_pay": gross, "gross_ytd": gytd, "taxable_this_pay": taxable,
        "tax_this_pay": tax, "net_this_pay": net, "net_ytd": nytd,
        "super_lines": sup, "split_deposits": [{"label": a, "amount": to_num(b)} for a, b in split],
        "notes": notes, "source_pages": [pg] if pg else [],
    }


# ----------------------------------------------------------------------------- rental statement

def parse_rental(pages):
    t = "\n".join(pages)
    agent = re.match(r"\s*(.+?)\n", t)
    prop, _ = find(pages, r"Income\s*\n(\d+[^\n]*?\d{4})")
    date, _ = find(pages, r"Date\s+(\d{2}/\d{2}/\d{4})")
    stno, _ = find(pages, r"Statement No\s+(\d+)")
    inc, pg = money_after(pages, r"Total Income")
    exp, _ = money_after(pages, r"Total Expenses")
    dist, _ = money_after(pages, r"Total Distribution of Funds")
    rent_rows = re.findall(r"^Rent\s+\$([\d,]+\.\d{2})\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}/\d{2}/\d{4})", t, re.M)
    cur = [r for r in rent_rows if to_num(r[0]) and to_num(r[0]) > 0]
    cur.sort(key=lambda r: parse_date(r[2]) or datetime.date.min)
    latest = cur[-1] if cur else None
    deds = re.findall(r"^([A-Za-z][^\n]*?)\s+[A-Za-z ]*Trust\s+-\$([\d,]+\.\d{2})\s+-\$([\d,]+\.\d{2})|^([A-Za-z][^\n]*?)\s+[A-Za-z ]*\s+-\$([\d,]+\.\d{2})\s+-\$([\d,]+\.\d{2})$", t, re.M)
    notes = []
    if latest:
        d0, d1 = parse_date(latest[1]), parse_date(latest[2])
        if d0 and d1 and (d1 - d0).days < 25:
            notes.append("Latest rent period is short (%s to %s); check whether the statement is a partial or part-paid period before annualising." % (latest[1], latest[2]))
    return {
        "agent": agent.group(1).strip() if agent else None, "statement_date": iso(parse_date(date)),
        "statement_no": stno, "property": re.sub(r"\s+", " ", prop) if prop else None,
        "total_income": inc, "total_expenses": exp, "distributed_to_owner": dist,
        "latest_rent_amount": to_num(latest[0]) if latest else None,
        "latest_rent_period": [latest[1], latest[2]] if latest else None,
        "notes": notes, "source_pages": [pg] if pg else [],
    }


# ----------------------------------------------------------------------------- ATO: NOA + HELP

def parse_noa(pages):
    yr, _ = find(pages, r"Tax\s*period\s*ending\s*(\d+\s*\w+\s*\d{4})")
    ti, pg = find(pages, r"taxable\s*income\s*is\s*\$?([\d,]+)")
    issued, _ = find(pages, r"Date\s*of\s*issue\s*(\d+\s*\w+\s*\d{4})")
    name, _ = find(pages, r"\n\s*((?:MR|MRS|MISS|MS|DR)\s[A-Z ]+)\n")
    tfn, _ = find(pages, r"Tax\s*file\s*number\s*([\d ]+)")
    def num(label):
        v, _ = find(pages, label + r"[^\d\n]*?([\d,]+\.\d{2})")
        return to_num(v)
    help_debt, _ = find(pages, r"accumulated\s*HELP\s*debt\s*at\s*[\d\w\s]+?was\s*\$([\d,]+\.\d{2})")
    return {
        "taxpayer": name.strip() if name else None, "tfn_masked": mask_id(tfn, 3) if tfn else None,
        "tax_year_ending": yr, "issued": issued, "taxable_income": to_num(ti),
        "tax_on_taxable_income": num(r"Tax\s*on\s*your\s*taxable\s*or\s*net\s*income"),
        "medicare_levy": num(r"Medicare\s*levy"), "phi_rebate_reduction": num(r"Excess\s*private\s*health"),
        "compulsory_help_repayment": num(r"Compulsory\s*Higher\s*Education\s*Loan\s*repayment"),
        "payg_instalments": num(r"PAYG\s*instalments"), "payg_withholding": num(r"PAYG\s*withholding"),
        "outcome": num(r"Outcome\s*of\s*this\s*notice"), "accumulated_help_debt_at_1_june": to_num(help_debt),
        "notes": (["Small business income tax offset claimed: confirm business structure/income with the accountant."]
                  if re.search(r"Small\s*business\s*income\s*tax\s*offset", "\n".join(pages), re.I) else []),
        "source_pages": [pg] if pg else [],
    }


def parse_help(pages):
    name, _ = find(pages, r"Name\s+([A-Za-z ]+)\n")
    help_b, pg = find(pages, r"Higher Education Loan Program \(HELP\)[^\n]*\n\s*Balance\s+(\$[\d,]+\.\d{2})")
    ssl_b, _ = find(pages, r"Student Start-up Loan \(SSL\)[^\n]*\n\s*Balance\s+(\$[\d,]+\.\d{2})")
    date, _ = find(pages, r"^(\d{2}/\d{2}/\d{4})", flags=re.M)
    return {"holder": name.strip() if name else None, "help_balance": to_num(help_b), "ssl_balance": to_num(ssl_b),
            "printed": iso(parse_date(date)), "notes": [], "source_pages": [pg] if pg else []}


# ----------------------------------------------------------------------------- super / insurance (candidates)

_FUNDS = ["UniSuper", "Mercer", "AustralianSuper", "Aware Super", "Hostplus", "REST", "Cbus", "HESTA", "Vision Super",
          "Colonial First State", "CFS", "MLC", "AMP", "Netwealth", "Macquarie", "BT Super", "Insignia", "Qantas Super", "Sunsuper", "Brighter Super", "NGS Super", "Australian Retirement Trust", "MetLife"]


def _candidates(pages, label_rx, limit=25):
    out = []
    for i, t in enumerate(pages):
        for line in t.split("\n"):
            if re.search(label_rx, line, re.I) and re.search(r"\$\s?[\d,]+", line) and len(line) <= 110 and not re.search(r"debited|if you have|please", line, re.I):
                out.append({"page": i + 1, "line": re.sub(r"\s+", " ", line).strip()[:200]})
                if len(out) >= limit:
                    return out
    return out


def parse_super_statement(pages):
    t = "\n".join(pages)
    fund = next((f for f in _FUNDS if re.search(r"\b" + re.escape(f) + r"\b", t, re.I)), None)
    closing, pg = find(pages, r"(?:Total\s*)?closing\s*balance(?:\s*as)?\s*at[^$\n]*(?:\n[^$\n]*)?\$([\d,]+\.\d{2})")
    opening, _ = find(pages, r"(?:Total\s*)?opening\s*balance(?:\s*as)?\s*at[^$\n]*\$([\d,]+\.\d{2})")
    as_at, _ = find(pages, r"closing\s*balance\s*(?:as\s*)?at\s*(\d{1,2}\s*\w+\s*\d{4})")
    member, _ = find(pages, r"Member\s*(?:number|no\.?):?\s*([A-Z]*\d+)")
    product, _ = find(pages, r"Product:?\s*([A-Za-z0-9 ]+?)\s*\n")
    ben, _ = find(pages, r"Beneficiary nomination:?\s*([A-Za-z \-]+?)\s*\n")
    no_ins = bool(re.search(r"(don.t|didn.t|do not) have (any )?insurance", t, re.I))
    pe = None
    mper = re.search(r"(?:\d{1,2}\s*\w+)(?:\s*\d{4})?\s*(?:–|-|to)\s*(\d{1,2}\s*\w+\s*\d{4})", (pages[0] if pages else "")[:600])
    if mper:
        pe = parse_date(re.sub(r"\s+", " ", mper.group(1)))
    return {
        "period_end": iso(pe),
        "fund": fund, "product": product.strip() if product else None, "member_masked": mask_id(member) if member else None,
        "opening_balance": to_num(opening), "closing_balance": to_num(closing), "balance_as_at_text": as_at,
        "no_insurance_in_super": no_ins or None, "beneficiary_nomination": ben.strip() if ben else None,
        "candidates": _candidates(pages, r"contribution|rollover|investment returns|insurance premium|death|tpd|total and permanent|income protection|fees and costs|withdrawal|taxes"),
        "notes": (["Garbled text layer in this PDF: figures verified by regex only; check against the document."]
                  if "garbled" in t else []),
        "source_pages": [pg] if pg else [],
    }


def parse_insurance(pages):
    t = "\n".join(pages)
    insurer = next((n for n in ["MetLife", "TAL", "Zurich", "AIA", "OnePath", "Resolution Life", "Chubb", "Hannover", "Comminsure", "Clearview", "Integrity", "NobleOak", "Neos"] if re.search(r"\b" + n + r"\b", t, re.I)), None)
    policy, _ = find(pages, r"Policy\s*(?:No\.?|Number):?\s*([A-Z]{0,3}\d{6,})")
    if not policy:
        policy, _ = find(pages, r"Member\s*Number:?\s*([A-Z]{0,3}\d{6,})")
    life, _ = find(pages, r"Life\s*Insured:?\s*([A-Z][A-Za-z]+(?: [A-Z][A-Za-z]+){1,3})")
    if life:
        life = re.sub(r"\s+Valid.*$", "", life)
    prem_m, _ = find(pages, r"(?:New\s*)?Monthly\s*Premium:?\s*\$([\d,]+\.\d{2})")
    prem_y, _ = find(pages, r"(?:Annual|Yearly)\s*Premium:?\s*\$([\d,]+\.\d{2})")
    adviser, _ = find(pages, r"Adviser:?\s*([A-Z][A-Za-z ]+?(?:Pty Ltd|Limited)?)\s*\n")
    structure = "super" if re.search(r"superannuation fund|within superannuation", t, re.I) else ("personal" if re.search(r"Policy Owner", t, re.I) else None)
    benes = re.findall(r"^([A-Z][a-z]+ [A-Z][a-z]+)\s+(Spouse[^\d%]*|Child|Parent|Estate)\s+(\d+%)\s+(Binding|Non-?Binding|Non Binding)", t, re.M)
    return {
        "insurer": insurer, "policy_number_masked": mask_id(policy) if policy else None, "life_insured": life.strip() if life else None,
        "ownership_structure_guess": structure, "premium_monthly": to_num(prem_m), "premium_annual": to_num(prem_y),
        "adviser_on_policy": adviser.strip() if adviser else None,
        "beneficiaries": [{"name": a, "relationship": b.strip(), "pct": c, "type": d} for a, b, c, d in benes],
        "cover_candidates": _candidates(pages, r"death|life cover|tpd|total and permanent|disablement|trauma|critical illness|income protection|ip benefit|benefit\b|sum insured|premium"),
        "notes": ["Insurance layouts vary: confirm each cover amount, waiting period, benefit period and premium type (stepped/level) against the document before use."],
    }


def parse_generic(pages):
    return {"candidates": _candidates(pages, r"balance|total|value|amount|payable|due|rate|limit"), "notes": ["No dedicated parser for this document type: read the extracted text."]}


PARSERS = {
    "bank_statement": parse_bank_statement, "offset_account": parse_bank_statement,
    "home_loan": parse_home_loan, "credit_card": parse_credit_card, "payslip": parse_payslip,
    "rental_statement": parse_rental, "noa": parse_noa, "help_balance": parse_help,
    "super_statement": parse_super_statement, "insurance_statement": parse_insurance,
}
