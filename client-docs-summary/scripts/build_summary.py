#!/opt/homebrew/bin/python3
"""
build_summary.py -- one dated "Client Document Summary" Word file per client: every document
received, what information was gathered from it, and which part of the advice it feeds.

Usage:
  build_summary.py --client-folder "<client folder>" --tag "Part 1 - 2026-11-04" [--facts FILE]
                   [--annotations FILE] [--out-dir DIR]

Reads <client>/Brightly/client-docs/facts.json (written by client-docs-reader; run that first)
and writes  <client>/Brightly/Client Document Summary - <tag>.docx  (never overwrites another tag).

--annotations is an optional JSON the paraplanner/agent keeps in the client's Brightly folder for
documents the reader cannot interpret (screenshots, valuations, notes):
  {"<file name or path suffix>": {"gathered": "what we took from it", "used_for": "advice area"}}
An entry whose key matches no document (e.g. "Client-stated: off work") is listed under "Information the
client told us (no document)"; nothing in annotations is dropped.

This file REPORTS what the documents show and where it will be used. It makes no recommendation and
no outcome claim. Figures are "as shown in" the document; anything the client tells us instead of
documenting is added by hand in annotations and is labelled client-stated.
"""
import argparse
import collections
import datetime
import io
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from atomic_write import atomic_write_bytes  # noqa: E402
import estate_scope  # noqa: E402  vendored copy of shared/estate_scope.py

NAVY, MAGENTA = "16274D", "E6006E"
FONT = "Calibri"

TYPE_LABEL = {
    "scope_notes": "Scoping notes", "fact_finder": "Fact finder", "noa": "Notice of assessment", "tax_return": "Tax return",
    "help_balance": "HELP / SSL balance", "payslip": "Payslip", "rental_statement": "Rental statement",
    "credit_card": "Credit card statement", "home_loan": "Home loan statement", "offset_account": "Offset account statement",
    "bank_statement": "Bank statement", "super_statement": "Super statement", "insurance_statement": "Insurance statement",
    "valuation": "Valuation", "depreciation": "Depreciation schedule", "purchase_contract": "Purchase contract",
    "rates_strata_insurance": "Rates / strata / landlord insurance", "school_fees": "School fee schedule",
    "bond_statement": "Bond / savings statement", "holdings_statement": "Holdings statement", "will_poa": "Will / POA",
    "centrelink": "Centrelink statement", "budget": "Budget", "image": "Image / screenshot", "other": "Other (not recognised)",
    "call_notes": "Call / meeting notes", "entity_financials": "Trust or company financials / return", "archive": "Zip archive",
}

# where each kind of document feeds the advice
USED_FOR = {
    "scope_notes": "Scope and fees; KYC note (goals, income, debts as stated at meeting 1)",
    "fact_finder": "KYC note; personal details, super and insurance inputs, risk profile",
    "noa": "Tax planning; income in the KYC note and SOA; HELP repayment",
    "tax_return": "Tax planning; investment property income and deductions; SOA income",
    "help_balance": "Mortgage and debt (HELP/SSL); tax planning (repayment); SOA liabilities",
    "payslip": "Cash flow (income, how pay is split); super contributions; KYC note and SOA income",
    "rental_statement": "Investment property (rent, costs); tax planning; SOA income",
    "credit_card": "Cash flow and budgeting (spending); Mortgage and debt (card liability)",
    "home_loan": "Mortgage and debt; Investment property (if the loan relates to it); SOA liabilities",
    "offset_account": "Cash flow and budgeting; Mortgage and debt (offset balance); SOA assets",
    "bank_statement": "Cash flow and budgeting; SOA assets and living expenses",
    "super_statement": "Super and insurance; tax planning (contributions); SOA assets",
    "insurance_statement": "Super and insurance (existing cover); SOA insurance in force",
    "valuation": "Mortgage and debt; Investment property; SOA assets",
    "depreciation": "Investment property; tax planning",
    "purchase_contract": "Investment property (cost base, loan history)",
    "rates_strata_insurance": "Investment property (holding costs)",
    "school_fees": "Education funding",
    "bond_statement": "Education funding; SOA assets",
    "holdings_statement": "Investments outside super; SOA assets",
    "will_poa": "Wider estate planning",
    "centrelink": "Cash flow (income)",
    "budget": "Cash flow and budgeting",
    "call_notes": "KYC note and advice goals (the clients' own answers, risk questions, scope confirmed)",
    "entity_financials": "Tax planning; Investment property (trust or company that owns it); SOA assets and income",
    "archive": "Check the archive is complete and its contents are in the folder",
    "image": "Review manually: add a note in annotations",
    "other": "Review manually: add a note in annotations",
}


def money(v, dp=0):
    if v is None:
        return "not shown"
    return ("-" if v < 0 else "") + "$" + format(abs(v), ",.%df" % dp)


def _join(parts):
    return "; ".join(p for p in parts if p)


def gathered(d):
    """One readable line of what was taken from a document. Only facts the reader actually found."""
    p = d.get("parsed") or {}
    t = d["type"]
    if t in ("call_notes", "entity_financials", "archive"):
        return {"call_notes": "record of the meeting/call: goals, risk answers, scope and fee options as discussed", "entity_financials": "text extracted; figures to be recorded by hand", "archive": "contents listed, not opened"}[t]
    core = {"rental_statement": ("property", "latest_rent_amount", "distributed_to_owner"), "home_loan": ("balance_owing", "scheduled_repayment"), "payslip": ("gross_this_pay", "annual_salary"), "super_statement": ("closing_balance",)}.get(t)
    if core and not any(p.get(k) for k in core):
        return "figures not read automatically; see notes added by the paraplanner"
    if t == "payslip":
        return _join(["%s%s" % (p.get("position") or "", (" at " + p["employer"]) if p.get("employer") else ""),
                      "annual salary %s" % money(p.get("annual_salary")) if p.get("annual_salary") else "",
                      "gross this pay %s, year to date %s" % (money(p.get("gross_this_pay")), money(p.get("gross_ytd"))),
                      "net pay printed %s" % money(p.get("net_this_pay"), 2),
                      "super paid to %s" % ", ".join(s["label"] for s in p.get("super_lines", [])) if p.get("super_lines") else "",
                      "part of the pay is deposited to a second account" if p.get("split_deposits") else ""])
    if t == "noa":
        return _join(["year ended %s" % p.get("tax_year_ending"), "taxable income %s" % money(p.get("taxable_income")),
                      "HELP repayment %s" % money(p.get("compulsory_help_repayment"), 2),
                      "accumulated HELP debt at 1 June %s" % money(p.get("accumulated_help_debt_at_1_june"), 2) if p.get("accumulated_help_debt_at_1_june") else "",
                      "small business income tax offset claimed" if p.get("notes") else ""])
    if t == "help_balance":
        return _join(["HELP balance %s" % money(p.get("help_balance"), 2), "Student Start-up Loan %s" % money(p.get("ssl_balance"), 2), "printed %s" % p.get("printed")])
    if t == "home_loan":
        return _join(["%s loan %s" % (p.get("lender") or "", p.get("account_masked") or ""), "balance owing %s at %s" % (money(p.get("balance_owing"), 2), p.get("period_end")),
                      "scheduled repayment %s" % money(p.get("scheduled_repayment"), 2), p.get("repayment_type"),
                      "expiry %s" % p.get("loan_expiry") if p.get("loan_expiry") else "",
                      "%s linked offset account(s)" % p.get("linked_offset_accounts") if p.get("linked_offset_accounts") else "",
                      "arrears %s" % money(p.get("arrears"), 2) if p.get("arrears") else ""])
    if t in ("offset_account", "bank_statement"):
        return _join(["account %s" % p.get("account_masked"), "%s to %s" % (p.get("period_start"), p.get("period_end")),
                      "closing balance %s" % money(p.get("closing_balance"), 2), "transactions summarised into the cash-flow budget (not stored)"])
    if t == "credit_card":
        return _join(["card %s" % p.get("card_masked"), "%s to %s" % (p.get("period_start"), p.get("period_end")), "limit %s" % money(p.get("credit_limit")),
                      "balance as printed %s" % money(p.get("closing_balance_as_printed"), 2), "spending summarised into the cash-flow budget"])
    if t == "rental_statement":
        return _join([p.get("property"), "latest rent %s (%s)" % (money(p.get("latest_rent_amount")), " to ".join(p.get("latest_rent_period") or [])),
                      "paid to owner %s" % money(p.get("distributed_to_owner"), 2)])
    if t == "super_statement":
        return _join(["%s %s" % (p.get("fund") or "super fund", p.get("product") or ""), "closing balance %s (to %s)" % (money(p.get("closing_balance"), 2), p.get("period_end")),
                      "no insurance held in this fund" if p.get("no_insurance_in_super") else "insurance details to confirm against the statement"])
    if t == "insurance_statement":
        return _join([p.get("insurer"), "policy %s" % p.get("policy_number_masked") if p.get("policy_number_masked") else "",
                      "premium %s a month" % money(p.get("premium_monthly"), 2) if p.get("premium_monthly") else "",
                      "%d cover line(s) found, to be confirmed against the document" % len(p.get("cover_candidates", []))])
    if t == "scope_notes":
        return "modules in scope, fee options, meeting 1 notes"
    if t == "fact_finder":
        return "client details and qualitative answers (read by the KYC note step)"
    if t in ("image", "other"):
        return "not read automatically"
    return "text extracted; figures to be recorded by hand"


def build(facts, annotations, tag, kyc_texts=None):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    doc = Document()
    doc.styles["Normal"].font.name = FONT
    doc.styles["Normal"].font.size = Pt(10)

    def heading(text, size=13, colour=NAVY):
        r = doc.add_paragraph().add_run(text)
        r.bold, r.font.name, r.font.size = True, FONT, Pt(size)
        r.font.color.rgb = RGBColor.from_string(colour)

    def para(text, italic=False):
        r = doc.add_paragraph().add_run(text)
        r.italic, r.font.name = italic, FONT

    def table(headers, rows):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            c.text = ""
            r = c.paragraphs[0].add_run(h)
            r.bold, r.font.size, r.font.name = True, Pt(9), FONT
            r.font.color.rgb = RGBColor(255, 255, 255)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), NAVY)
            c._tc.get_or_add_tcPr().append(shd)
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                r = cells[i].paragraphs[0].add_run("" if v is None else str(v))
                r.font.size, r.font.name = Pt(9), FONT
        doc.add_paragraph()

    docs = [d for d in facts["documents"] if not any(f.startswith("duplicate_of") for f in d.get("flags", []))]
    scope = facts.get("scope") or {}
    heading("Client document summary: %s" % facts["client"], 18)
    para("%s. Prepared %s from the documents held in the client folder. This summary lists each document received, what was taken from it, and where it is used in the advice. Figures are as shown in the documents; nothing here is a recommendation." % (tag, datetime.date.today().isoformat()), italic=True)
    heading("Basis")
    table(["Item", "Detail"], [
        ["Clients", ", ".join(facts.get("partners") or [facts["client"]])],
        ["Scoping notes", "%s (meeting %s)" % (scope.get("source_pdf") or "not found", scope.get("meeting_date") or "date not found")],
        ["Modules in scope", ", ".join(scope.get("modules") or []) or "not found"],
        ["Documents held", "%d, as read on %s" % (len(docs), (facts.get("generated") or "")[:10])],
    ])

    heading("Documents received and what we took from them")
    newest = {}
    for d in docs:
        if d.get("group") and d.get("period_end") and (d["group"] not in newest or d["period_end"] > newest[d["group"]]["period_end"]):
            newest[d["group"]] = d
    rows = []
    for d in sorted(docs, key=lambda x: (x["type"], x.get("period_end") or "", x["file"])):
        ann = next((v for k, v in annotations.items() if d["file"].endswith(k) or k == d["file"].split("/")[-1]), {})
        notes = []
        if d.get("group") in newest and newest[d["group"]] is not d and d.get("period_end"):
            notes.append("earlier statement; latest is %s" % newest[d["group"]]["file"].split("/")[-1])
        if d.get("stale"):
            notes.append("older than 90 days")
        if any("no_text_layer" in f for f in d.get("flags", [])):
            notes.append("scanned pages")
        if any("garbled" in f for f in d.get("flags", [])):
            notes.append("text layer needs checking")
        if ("image" in d["type"] or "other" == d["type"]) and not ann:
            notes.append("manual review")
        if ann.get("note"):
            notes.append(ann["note"])
        rows.append([d["file"].split("/")[-1], TYPE_LABEL.get(d["type"], d["type"]), ", ".join(d["owners"]) or "owner to confirm",
                     d.get("period_end") or "", ann.get("gathered") or gathered(d), ann.get("used_for") or USED_FOR.get(d["type"], ""), "; ".join(notes)])
    table(["Document", "Type", "Whose", "As at", "Information gathered", "Used for", "Notes"], rows)

    # Annotations that match no document: what the client told us instead of sending something,
    # or a note whose file name no longer matches. Shown, never dropped.
    matched = {k for k in annotations for d in docs if d["file"].endswith(k) or k == d["file"].split("/")[-1]}
    unmatched = [(k, v) for k, v in annotations.items() if k not in matched and isinstance(v, dict)]
    if unmatched:
        heading("Information the client told us (no document)")
        crow = []
        for k, v in unmatched:
            g = (v.get("gathered") or "").strip()
            if g.lower().startswith("client-stated"):
                crow.append([k, g, v.get("used_for") or "", v.get("note") or ""])
            else:
                crow.append([k, g, v.get("used_for") or "", "; ".join(x for x in (v.get("note"), "no matching document found: check the file name") if x)])
        table(["Item", "Information", "Used for", "Notes"], crow)
        para("Client-stated information is used on that basis until a document confirms it.", italic=True)

    heading("What has been gathered, by advice area")
    areas = collections.OrderedDict((m, []) for m in ["Super and insurance", "Cash flow and budgeting", "Mortgage and debt", "Investment property", "Tax planning", "Education funding"])
    keymap = {"super": "Super and insurance", "insurance": "Super and insurance", "cash flow": "Cash flow and budgeting", "mortgage": "Mortgage and debt",
              "investment property": "Investment property", "tax": "Tax planning", "education": "Education funding"}
    for d in docs:
        uf = (USED_FOR.get(d["type"], "")).lower()
        for k, area in keymap.items():
            if k in uf and d["file"].split("/")[-1] not in areas[area]:
                areas[area].append(d["file"].split("/")[-1])
    in_scope = set(scope.get("modules") or [])
    table(["Advice area", "In scope", "Documents supporting it"], [[a, "yes" if a in in_scope else "no", "; ".join(v) or "none received"] for a, v in areas.items()])

    heading("Still to come")
    open_items = [c for c in facts.get("checklist", []) if c["status"] in ("missing", "partial", "stale")]
    if open_items:
        table(["Module", "Document asked for", "Status", "Detail"], [[c["module"], c["requested"], c["status"], c["detail"]] for c in open_items])
    else:
        para("Nothing outstanding against the scope document lists.")
    para("The clients may give any of these by telling us instead of sending the document. Anything given that way is recorded as client-stated and used on that basis.", italic=True)
    # What the scope tool says to cover on the follow-up call, for the modules in scope: these are
    # gathered as answers (client-stated), not documents.
    mn = facts.get("meeting_notes") or {}
    ask = [[m, q] for m in ["About the client"] + list(scope.get("modules") or []) for q in (mn.get(m) or {}).get("follow_up_call", [])]
    if ask:
        heading("To ask on the follow-up call (no document needed)", 11)
        table(["Module", "Question"], ask)

    # Estate planning beyond nominations (2026-11-24): when Wider estate planning is not in
    # scope but the KYC notes, scoping notes or annotations show the client wants more than
    # super nominations and the will, or the documents show trusts and companies, tell the
    # adviser and paraplanner here so they can decide on scope and what to gather.
    if not estate_scope.wider_estate_in_scope(modules=scope.get("modules")):
        texts = list(kyc_texts or [])
        texts += [(v or {}).get("notes_text", "") for v in mn.values() if isinstance(v, dict)]
        texts += [" ".join(str(x) for x in v.values()) if isinstance(v, dict) else str(v) for v in annotations.values()]
        ehits = estate_scope.detect(texts)
        held = [d["file"].split("/")[-1] for d in docs if d["type"] in ("will_poa", "entity_financials")]
        if ehits or held:
            heading("For the adviser: estate planning beyond nominations")
            flags = [h for h in ehits if h["level"] == "flag"]
            checks = [h for h in ehits if h["level"] == "check"]
            para("Estate planning in this advice is limited to super beneficiary nominations and the will, and Wider estate planning is not in scope. "
                 + ("The client has raised more than that." if flags else "These circumstances usually need wider estate work.")
                 + " This is for the adviser's decision; it is not advice.", italic=True)
            rows = [[h["label"], h["quote"]] for h in flags + checks]
            rows += [["Document held", f] for f in held]
            table(["What we found", "Where it comes from (as written)"], rows)
            para(estate_scope.DECISION)
            para("If the scope is widened, gather:")
            for g in estate_scope.GATHER:
                doc.add_paragraph(g, style="List Bullet")

    heading("Reliance and limits")
    for line in ["Figures are as shown in each document at its own date. Loan, card and account balances are snapshots.",
                 "Bank and card transactions are summarised into category averages and are not kept in this file.",
                 "Insurance cover amounts, waiting and benefit periods are confirmed against the source document before use.",
                 "Where a document could not be read, or is missing, the related advice depends on what the client tells us, and the file says so."]:
        doc.add_paragraph(line, style="List Bullet")
    return doc


def read_kyc_texts(client_folder):
    """Paragraph text of the client's current KYC file notes (one per partner), for the
    estate scope check. Superseded and archived copies are skipped; none found is fine."""
    out = []
    try:
        from docx import Document
    except ImportError:
        return out
    for root, dirs, files in os.walk(client_folder):
        dirs[:] = [d for d in dirs if not any(x in d.lower() for x in ("superseded", "archive", "brightly"))]
        for f in files:
            if f.lower().endswith(".docx") and "kyc" in f.lower() and "file note" in f.lower() and not f.startswith("~$"):
                try:
                    out += [p.text for p in Document(os.path.join(root, f)).paragraphs if p.text.strip()]
                except Exception:
                    pass
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--client-folder", required=True)
    ap.add_argument("--tag", required=True, help='e.g. "Part 1 - 2026-11-04"')
    ap.add_argument("--facts")
    ap.add_argument("--annotations")
    ap.add_argument("--out-dir")
    a = ap.parse_args()
    facts_path = a.facts or os.path.join(a.client_folder, "Brightly", "client-docs", "facts.json")
    if not os.path.exists(facts_path):
        print(json.dumps({"error": "facts.json not found", "hint": "run client-docs-reader/read_docs.py for this client first", "path": facts_path}))
        return 2
    facts = json.load(open(facts_path, encoding="utf-8"))
    ann_path = a.annotations or os.path.join(a.client_folder, "Brightly", "client-docs", "annotations.json")
    ann = json.load(open(ann_path, encoding="utf-8")) if os.path.exists(ann_path) else {}
    out = a.out_dir or os.path.join(a.client_folder, "Brightly")
    dest = os.path.join(out, "Client Document Summary - %s.docx" % a.tag)
    if os.path.exists(dest):
        print(json.dumps({"error": "that tag already exists; use a new tag for a new part", "path": dest}))
        return 2
    buf = io.BytesIO()
    build(facts, ann, a.tag, kyc_texts=read_kyc_texts(a.client_folder)).save(buf)
    atomic_write_bytes(buf.getvalue(), dest)
    print(json.dumps({"output": dest, "documents": len(facts["documents"]), "annotations_used": len(ann)}, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
