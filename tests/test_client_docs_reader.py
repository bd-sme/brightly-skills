#!/usr/bin/env python3
"""
Tests for client-docs-reader. Synthetic text only: no client documents live in this repo.

Run:  python3 -m pytest tests/test_client_docs_reader.py   (or: python3 tests/test_client_docs_reader.py)
"""
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, "..", "client-docs-reader", "scripts")
sys.path.insert(0, SCRIPTS)

import cdr_lib as L  # noqa: E402
import cdr_parsers as P  # noqa: E402
import read_docs as R  # noqa: E402

LEDGER = [
    "Electronic Statement\nStatement Period\n01 March 2026 - 31 March 2026\nWestpac Choice\nOpening Balance + $1,000.00\n"
    "Total Credits + $3,500.00\nTotal Debits - $450.00\nClosing Balance + $4,050.00\n"
    "DATE TRANSACTION DESCRIPTION DEBIT CREDIT BALANCE\n"
    "01/03/26 STATEMENT OPENING BALANCE 1,000.00\n"
    "02/03/26 Deposit Online Salary Example Pty Ltd\nPay 3,500.00 4,500.00\n"
    "05/03/26 Debit Card Purchase Coles Online Hawthorn\nAus 150.00 4,350.00\n"
    "06/03/26 Eftpos Debit Cafe Example Melbourne\n06/03 300.00 4,050.00\n"
    "31/03/26 CLOSING BALANCE 4,050.00\n"
]


def test_ledger_direction_from_balance(failures):
    r = P.parse_bank_statement(LEDGER)
    tx = r["_txns"]
    if len(tx) != 3:
        failures.append("expected 3 transactions, got %d" % len(tx))
        return
    if not (tx[0]["credit"] and tx[0]["amount"] == 3500.0):
        failures.append("salary should be a 3,500 credit: %r" % tx[0])
    if tx[1]["credit"] or tx[1]["amount"] != 150.0:
        failures.append("coles should be a 150 debit: %r" % tx[1])
    if r["notes"]:
        failures.append("clean statement should reconcile, got notes %r" % r["notes"])
    if r["closing_balance"] != 4050.0 or r["opening_balance"] != 1000.0:
        failures.append("balances wrong: %r %r" % (r["opening_balance"], r["closing_balance"]))


def test_reconciliation_flags_mismatch(failures):
    bad = [LEDGER[0].replace("Total Credits + $3,500.00", "Total Credits + $9,999.00")]
    r = P.parse_bank_statement(bad)
    if not any("reconcile" in n for n in r["notes"]):
        failures.append("mismatched statement totals must raise a note")


def test_transactions_not_in_parsed_output_after_pop(failures):
    r = P.parse_bank_statement(LEDGER)
    r.pop("_txns")
    blob = json.dumps(r, default=str)
    if "Coles" in blob or "Salary Example" in blob:
        failures.append("raw transaction text leaked into the facts dict")


def test_budget_excludes_transfers_and_double_counts(failures):
    txns = [
        {"date": R.datetime.date(2026, 3, 2), "desc": "Deposit Salary Example Pty Ltd", "amount": 3500.0, "credit": True},
        {"date": R.datetime.date(2026, 3, 5), "desc": "Debit Card Purchase Coles", "amount": 150.0, "credit": False},
        {"date": R.datetime.date(2026, 3, 6), "desc": "Withdrawal Mobile Tfr Rocket Repa Mortgage", "amount": 2000.0, "credit": False},
        {"date": R.datetime.date(2026, 3, 7), "desc": "Deposit Online Tfr Westpac Cho transfer", "amount": 500.0, "credit": True},
        {"date": R.datetime.date(2026, 3, 8), "desc": "Debit Card Purchase Coles", "amount": 150.0, "credit": False},
    ]
    doc = {"id": "x", "label": "Account ****1", "kind": "bank_statement", "account_key": "bank:1",
           "period_start": R.datetime.date(2026, 3, 1), "period_end": R.datetime.date(2026, 3, 31), "txns": txns}
    b = R.build_budget([doc, dict(doc, id="y")], {}, R.datetime.date(2026, 4, 1))  # same statement twice = overlap
    c = b["categories"]
    if c.get("Groceries", {}).get("total") != 300.0:
        failures.append("overlapping statements must not double count: %r" % c.get("Groceries"))
    if "Salary / wages" not in c or c["Salary / wages"]["total"] != 3500.0:
        failures.append("salary missing/doubled: %r" % c.get("Salary / wages"))
    if c.get("Mortgage repayment", {}).get("kind") != "debt":
        failures.append("mortgage repayment should be debt service")
    if "Internal transfer" in c and c["Internal transfer"]["total"]:
        failures.append("incoming own-account transfer must not appear as income or spend")
    if b["monthly_surplus_before_debt_service"] <= 0:
        failures.append("expected positive surplus before debt service")


# CommBank NetBank "Transaction Summary": a letter listing transactions, signed amounts, running balance.
# Synthetic: invented names, merchants and numbers.
CBA = [
    "Account Number 012345 98765432\nPage 1 of 2\nPAT EXAMPLE\n1 EXAMPLE ST\nEXAMPLETOWN VIC 3000\n18 November 2026\n"
    "Dear PAT EXAMPLE,\nHere’s your account information and a list of transactions from 01/09/26-30/11/26.\n"
    "Account name PAT EXAMPLE\nBSB 012345\nAccount number 98765432\nAccount type Smart Access\n"
    "Date Transaction details Amount Balance\n"
    "02 Sep 2026 Salary EXAMPLE EMPLOYER Wage/salary 0001 $3,000.00 $4,000.00\n"
    "03 Sep 2026 GROCER EXAMPLE 12 EXAMPLETOWN VIC AUS -$100.00 $3,900.00\nCard xx1234\nValue Date: 01/09/2026\n"
    "03 Sep 2026 GROCER EXAMPLE 12 EXAMPLETOWN VIC AUS -$100.00 $3,800.00\nCard xx1234\nValue Date: 01/09/2026\n"
    "Created 18/11/26 04:38pm (Sydney/Melbourne time)\nWhile this letter is accurate at the time it’s produced,\n"
    "we’re not responsible for any reliance on this information. Transaction Summary v1.0.5",
    "Account Number 012345 98765432\nPage 2 of 2\nDate Transaction details Amount Balance\n"
    "05 Sep 2026 Transfer to CBA A/c NetBank -$500.00 $3,300.00\nRent share\n"
    "29 Nov 2026 Direct Credit 999 REFUND EXAMPLE $50.00 $3,350.00\n"
    "Any pending transactions haven’t been included in this list.\ncleared.\nKind regards,\nThe CommBank Team.\n"
    "Created 18/11/26 04:38pm (Sydney/Melbourne time)\nTransaction Summary v1.0.5",
]


def test_commbank_summary_parses(failures):
    if L.classify("export_2026.pdf", CBA) != "bank_statement":
        failures.append("CommBank Transaction Summary not classified as a bank statement by content: %s" % L.classify("export_2026.pdf", CBA))
    r = P.parse_bank_statement(CBA)
    tx = r["_txns"]
    if len(tx) != 5:
        failures.append("expected 5 transactions, got %d: %r" % (len(tx), [t["desc"] for t in tx]))
        return
    if not (tx[0]["credit"] and tx[0]["amount"] == 3000.0) or tx[1]["credit"] or tx[1]["amount"] != 100.0:
        failures.append("direction/amount wrong: %r" % tx[:2])
    if "Rent share" not in tx[3]["desc"] or "Card xx" in tx[1]["desc"] or "Value Date" in tx[1]["desc"]:
        failures.append("transfer reference should join the description; card/value-date lines should not: %r" % [t["desc"] for t in tx])
    if "CommBank Team" in tx[4]["desc"] or "pending" in tx[4]["desc"]:
        failures.append("letter footer leaked into the last description: %r" % tx[4]["desc"])
    want = {"institution": "Commonwealth Bank", "period_start": "2026-09-01", "period_end": "2026-11-30",
            "opening_balance": 1000.0, "closing_balance": 3350.0, "total_credits": 3050.0, "total_debits": 700.0}
    for k, v in want.items():
        if r.get(k) != v:
            failures.append("%s: wanted %r got %r" % (k, v, r.get(k)))
    if r["reconciliation"]["running_balance_breaks"] != 0 or r["notes"]:
        failures.append("clean summary should reconcile without notes: %r %r" % (r["reconciliation"], r["notes"]))
    facts_only = {k: v for k, v in r.items() if k != "_txns"}
    if not r["account_masked"] or "98765432" in json.dumps(facts_only, default=str):
        failures.append("account number must be masked: %r" % r["account_masked"])
    if r["account_holders"] != "PAT EXAMPLE":
        failures.append("account holder: %r" % r["account_holders"])


def test_commbank_newest_first_and_breaks(failures):
    lines = [l for l in CBA[0].split("\n") if l[:2].isdigit() and " 2026 " in l[:12]]
    newest_first = ["Date Transaction details Amount Balance\n" + "\n".join(reversed(lines)) + "\nTransaction Summary v1.0.5"]
    r = P.parse_bank_statement(newest_first)
    if [t["amount"] for t in r["_txns"]] != [3000.0, 100.0, 100.0] or r["reconciliation"]["running_balance_breaks"] != 0:
        failures.append("newest-first list should be put in date order and reconcile: %r %r" % (r["_txns"], r["reconciliation"]))
    broken = [newest_first[0].replace("$3,900.00", "$3,950.00")]
    r = P.parse_bank_statement(broken)
    if not any("running balance" in n for n in r["notes"]):
        failures.append("a running-balance break must raise a note: %r" % r["notes"])


def test_same_day_repeats_kept_overlap_not_doubled(failures):
    d = R.datetime.date
    txns = [{"date": d(2026, 9, 3), "desc": "Debit Card Purchase Coles", "amount": 100.0, "credit": False},
            {"date": d(2026, 9, 3), "desc": "Debit Card Purchase Coles", "amount": 100.0, "credit": False},
            {"date": d(2026, 9, 4), "desc": "Salary EXAMPLE EMPLOYER", "amount": 3000.0, "credit": True}]
    doc = {"id": "a", "label": "Account ****1", "kind": "bank_statement", "account_key": "bank:1",
           "period_start": d(2026, 9, 1), "period_end": d(2026, 9, 30), "txns": txns}
    one = R.build_budget([doc], {}, d(2026, 10, 1))["categories"]
    if one.get("Groceries", {}).get("total") != 200.0:
        failures.append("two identical purchases on one day in one statement must both count: %r" % one.get("Groceries"))
    overlap = R.build_budget([doc, dict(doc, id="b", txns=txns[:2])], {}, d(2026, 10, 1))["categories"]
    if overlap.get("Groceries", {}).get("total") != 200.0:
        failures.append("an overlapping statement must not add the repeats again: %r" % overlap.get("Groceries"))
    more = R.build_budget([doc, dict(doc, id="c", txns=txns[:2] + [dict(txns[0])])], {}, d(2026, 10, 1))["categories"]
    if more.get("Groceries", {}).get("total") != 300.0:
        failures.append("a later statement showing a third identical purchase should add only that one: %r" % more.get("Groceries"))


def test_payslip_split_deposit_flag(failures):
    page = ("Staff Number: 1 Pay Date: 31/08/2026\nPay Period: 01/08/2026 To 31/08/2026\nAnnual Salary\nPosition Title: Engineer 120,000.00\n"
            "Gross 10,000.00 20,000.00\nTax 3,000.00 6,000.00\nNet Pay 2,000.00 4,000.00\nSecond Bank $ 5,000.00 10,000.00\n"
            "Example Pty Ltd\nABN 12 345 678 901\n")
    r = P.parse_payslip([page])
    if r["gross_this_pay"] != 10000.0 or r["net_this_pay"] != 2000.0:
        failures.append("payslip amounts wrong: %r" % r)
    if not any("rest appears to be paid to another account" in n for n in r["notes"]):
        failures.append("split deposit should be flagged: %r" % r["notes"])


def test_classify_by_content_with_collapsed_spaces(failures):
    noa = ["Taxperiodending 30 June 2025\nNotice of assessment - year ended 30 June 2025"]
    if L.classify("scan001.pdf", noa) != "noa":
        failures.append("NOA not recognised by content")
    pay = ["Pay Period: 01/08/2026 To 31/08/2026\nNet Pay 1.00 2.00"]
    if L.classify("whatever.pdf", pay) != "payslip":
        failures.append("payslip not recognised by content")
    if L.classify("Offset Savings.pdf", ["BSB Account Number\n123-456 987 654"]) != "offset_account":
        failures.append("offset statement not recognised")


def test_classify_insurance_before_super(failures):
    t = ["Annual Member Statement\nLife Insured: Pat Example\nSuperannuation Fund"]
    if L.classify("x.pdf", t) != "insurance_statement":
        failures.append("insurance-in-super statement should be insurance_statement")


def test_garbled_text_detected(failures):
    if not L._garbled("BBEENNEEFFIITT SSTTAATTEEMMEENNTT 3300 JJuunnee 22002266 TToottaall bbaallaannccee " * 6):
        failures.append("doubled-glyph text not detected")
    if L._garbled("This is a perfectly normal sentence about a statement and a balance for the year " * 4):
        failures.append("normal text wrongly flagged")


def test_mask_ids(failures):
    if L.mask_id("123 456 789", 3) != "******789":
        failures.append("TFN mask wrong")
    if "4111" in str(L.mask_id("411111234567891234")) or L.mask_id("411111234567891234")[-4:] != "1234":
        failures.append("long number should keep only last 4")


def test_clean_desc_drops_third_party_names(failures):
    d = L.clean_desc("Withdrawal-Osko Payment 1582260 Pat Q Example")
    if "Example" in d or "1582260" in d:
        failures.append("person-to-person payment details should be dropped: %r" % d)


MAIN = "3 months of statements for your main everyday account (the one your pay goes into)"


def _req():
    return json.load(open(os.path.join(SCRIPTS, "..", "references", "doc_requirements.json"), encoding="utf-8"))


def test_checklist_per_partner_and_months(failures):
    scope = {"modules": ["Cash flow and budgeting", "Tax planning"], "sections": {}}
    docs = [
        {"file": "b.pdf", "type": "noa", "owners": ["Pat Example"]},
        {"file": "c.pdf", "type": "bank_statement", "owners": ["Pat Example"]},
    ]
    cov = {"bank:1": {"label": "Account 1", "months_continuous": 1.5}}
    rows = R.check_requested(scope, _req(), docs, ["Pat Example", "Sam Example"], R.datetime.date(2026, 10, 1), cov)
    by = {r["requested"]: r for r in rows}
    if by["Latest notice of assessment, each partner"]["status"] != "partial":
        failures.append("NOA for one of two partners should be partial (Tax planning)")
    if by[MAIN]["status"] != "partial":
        failures.append("1.5 months of statements should be partial")
    if by["Any budget already kept"]["status"] != "not_received_optional":
        failures.append("optional missing doc should not be 'missing'")


def test_lean_lists_main_account_and_no_default_income_docs(failures):
    scope = {"modules": ["Cash flow and budgeting"], "sections": {}}
    docs = [{"file": "c.pdf", "type": "bank_statement", "owners": ["Pat Example"]},
            {"file": "d.pdf", "type": "bank_statement", "owners": ["Pat Example"]}]
    cov = {"bank:1": {"label": "Account 1", "months_continuous": 3.1}, "bank:2": {"label": "Account 2", "months_continuous": 1.0}}
    rows = R.check_requested(scope, _req(), docs, ["Pat Example"], R.datetime.date(2026, 10, 1), cov)
    by = {r["requested"]: r for r in rows}
    if by[MAIN]["status"] != "received":
        failures.append("3 months of the main account is enough; a shorter second account must not make it partial: %r" % by[MAIN])
    if "covered by questions" not in by[MAIN]["detail"]:
        failures.append("detail should say the other accounts are covered by questions: %r" % by[MAIN]["detail"])
    if any(r["module"] == "About the client" for r in rows):
        failures.append("no payslips or notice of assessment are requested by default: %r" % [r["requested"] for r in rows])


def test_ticked_lines_limit_request(failures):
    scope = {"modules": ["Tax planning"], "sections": {"Tax planning": {"document_lines": [
        {"text": "Latest notice of assessment, each partner", "ticked": True},
        {"text": "Carry-forward contribution figures from myGov (a screenshot is fine)", "ticked": False}]}}}
    rows = R.check_requested(scope, _req(), [], ["A B"], R.datetime.date(2026, 10, 1), {})
    mods = [r["requested"] for r in rows if r["module"] == "Tax planning"]
    if mods != ["Latest notice of assessment, each partner"]:
        failures.append("only ticked document lines should be requested, got %r" % mods)


def test_follow_up_items_join_wrapped_lines(failures):
    import read_scope
    got = read_scope._follow_items("- Emergency buffer\n- Other accounts and cards: what each is for,\nrough balances\n\n- Spending to change\n"
                                   "Set fees include GST and the super share.\nBrightday Australia\nDocument request email\n- not an item\n")
    if got != ["Emergency buffer", "Other accounts and cards: what each is for, rough balances", "Spending to change"]:
        failures.append("a wrapped item should be one item, and the fee notes / email after the last section must not be items: %r" % got)


def test_old_scope_wording_still_matches(failures):
    # a scope PDF made before the lean lists ticks the old wording; it must map to the new request,
    # and requests that were dropped must not come back
    scope = {"modules": ["Tax planning", "Investment property"], "sections": {
        "Tax planning": {"document_lines": [
            {"text": "Tax returns and notices of assessment, last 2 years, both partners", "ticked": True},
            {"text": "Private health insurance tax statement", "ticked": True}]},
        "Investment property": {"document_lines": [
            {"text": "Loan statements", "ticked": True}, {"text": "Depreciation schedule", "ticked": True}]}}}
    rows = R.check_requested(scope, _req(), [], ["A B"], R.datetime.date(2026, 10, 1), {})
    got = sorted(r["requested"] for r in rows)
    if got != ["Latest notice of assessment, each partner", "Latest statement for each investment loan"]:
        failures.append("old wording should map to the new requests only, got %r" % got)


def test_requirements_cover_every_scope_module(failures):
    sys.path.insert(0, SCRIPTS)
    import read_scope
    req = json.load(open(os.path.join(SCRIPTS, "..", "references", "doc_requirements.json"), encoding="utf-8"))
    for m in read_scope.MODULES:
        if m not in req["modules"]:
            failures.append("doc_requirements.json is missing module %r" % m)


def test_call_notes_are_not_typed_by_their_content(failures):
    quoting = ["Notice of assessment shows depreciation schedule, loan statement"]
    for name in ("Pat Example conversation notes.docx", "Scoping call - Pat Example - 2026-10-29.docx"):
        if L.classify(name, quoting) != "call_notes":
            failures.append("%s should be call_notes, got %s" % (name, L.classify(name, quoting)))


def test_new_document_layouts_are_recognised(failures):
    cases = {
        "payadvice": (["Pay Advice Example Pty Ltd Net $1.00"], "payslip"),
        "folio": (["Folio Summary Owner Name 3/9 Example Street"], "rental_statement"),
        "loan": (["Loan Number 1\nMaturity Date 30/01/2056"], "home_loan"),
        "trust": (["TRUST TAX RETURN Example Trust"], "entity_financials"),
    }
    for k, (pages, want) in cases.items():
        got = L.classify("doc_%s.pdf" % k, pages)
        if got != want:
            failures.append("%s: wanted %s got %s" % (k, want, got))


def test_first_name_inherits_shared_surname(failures):
    import read_scope
    for client, want in (("Pat and Sam Example", ["Pat Example", "Sam Example"]),
                         ("Pat Example & Sam Other", ["Pat Example", "Sam Other"]),
                         ("Pat Example", ["Pat Example"])):
        got = read_scope.split_partners(client)
        if got != want:
            failures.append("%r -> %r, wanted %r" % (client, got, want))


def test_zip_inspection_flags_truncated_and_unlisted(failures):
    import tempfile
    import zipfile
    with tempfile.TemporaryDirectory() as d:
        bad = os.path.join(d, "bad.zip")
        with open(bad, "wb") as f:
            f.write(b"PK" + b"\0" * (4096 - 2))  # 4096 bytes, not a real zip
        rec, exc = R.inspect_zip(bad, "bad.zip", set())
        if "corrupt_archive" not in rec["flags"] or "cut off" not in exc[0]["issue"]:
            failures.append("a power-of-two-sized invalid zip should be flagged as probably cut off: %r" % exc)
        good = os.path.join(d, "good.zip")
        with zipfile.ZipFile(good, "w") as zf:
            zf.writestr("a.pdf", "x")
            zf.writestr("b.pdf", "y")
        rec, exc = R.inspect_zip(good, "good.zip", {"a.pdf"})
        if not any(e["severity"] == "material" and "b.pdf" in e["issue"] for e in exc):
            failures.append("a document only inside the zip should be a material exception")
        rec, exc = R.inspect_zip(good, "good.zip", {"a.pdf", "b.pdf"})
        if any(e["severity"] == "material" for e in exc):
            failures.append("a zip that only repeats loose files should not be material")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            for m in f:
                fails.append("%s: %s" % (name, m))
    for m in fails:
        print("FAIL", m)
    print("%d failure(s)" % len(fails))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
