#!/opt/homebrew/bin/python3
"""
build_outputs.py -- turn facts.json into the four client-docs-reader outputs.

Usage:
  build_outputs.py --facts "<.../Brightly/client-docs/facts.json>" [--out-dir DIR] [--review review.json]

Writes, next to facts.json (or --out-dir):
  Client Documents Data.xlsx          every extracted figure, one sheet per topic, source file on each row
  KYC Supporting Documents Note.docx  plain-English block for the KYC note step
  SOA Fact-Find Tables.docx           income / liabilities / assets / expenses / insurance tables for the SOA step
  Documents Checklist.docx            requested-vs-received, with the exceptions list
(facts.json is already the structured JSON output.)

--review is an optional JSON the paraplanner/agent writes after reading the exceptions:
  {"resolved": [{"match": "text in an exception", "resolution": "what was decided"}],
   "notes": ["free text shown in the note"]}
Resolved exceptions are shown as resolved, never dropped.

Wording rule: these outputs REPORT what the documents say, with the source. They make no
recommendation and no outcome claim (advice-language rules). Figures are "as shown in".
"""
import argparse
import collections
import datetime
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from atomic_write import atomic_write_bytes  # noqa: E402

NAVY, MAGENTA, GREY = "16274D", "E6006E", "5C636B"
FONT = "Calibri"


def money(v, dp=0):
    if v is None:
        return "Not found"
    return ("-" if v < 0 else "") + "$" + format(abs(v), ",.%df" % dp)


def latest_by(items, key, date_key):
    best = {}
    for it in items:
        k = key(it)
        d = it.get(date_key) or ""
        if k not in best or d >= (best[k].get(date_key) or ""):
            best[k] = it
    return list(best.values())


def owner(it):
    return " & ".join(it.get("owners") or []) or "Owner to confirm"


def src(it):
    return it.get("file", "").split("/")[-1]


def gather(facts):
    f = facts["facts"]
    g = {}
    g["income"] = []
    for p in latest_by(f.get("payslip", []), lambda x: ",".join(x["owners"]), "pay_date"):
        g["income"].append({"who": owner(p), "what": "Employment (payslip)", "employer": p.get("employer"), "position": p.get("position"),
                            "annual": p.get("annual_salary"), "gross_ytd": p.get("gross_ytd"), "as_at": p.get("pay_date"),
                            "super_lines": p.get("super_lines"), "source": src(p)})
    g["tax"] = []
    for n in latest_by(f.get("noa", []), lambda x: ",".join(x["owners"]), "issued"):
        g["tax"].append({"who": owner(n), "year": n.get("tax_year_ending"), "taxable_income": n.get("taxable_income"),
                         "help_repayment": n.get("compulsory_help_repayment"), "outcome": n.get("outcome"), "source": src(n), "notes": n.get("notes")})
    g["help"] = [{"who": owner(h), "help": h.get("help_balance"), "ssl": h.get("ssl_balance"), "printed": h.get("printed"), "source": src(h)} for h in f.get("help_balance", [])]
    loans = latest_by(f.get("home_loan", []), lambda x: x.get("account_masked") or x["file"], "period_end")
    g["loans"] = [{"who": owner(x), "lender": x.get("lender"), "account": x.get("account_masked"), "balance": x.get("balance_owing"),
                   "repayment": x.get("scheduled_repayment"), "type": x.get("repayment_type"), "expiry": x.get("loan_expiry"),
                   "offsets": x.get("linked_offset_accounts"), "as_at": x.get("period_end"), "arrears": x.get("arrears"), "source": src(x)} for x in loans]
    g["cards"] = [{"card": c.get("card_masked"), "limit": c.get("credit_limit"), "closing": c.get("closing_balance_as_printed"), "as_at": c.get("period_end"), "source": src(c)}
                  for c in latest_by(f.get("credit_card", []), lambda x: x.get("card_masked") or x["file"], "period_end")]
    accts = []
    for d in facts["documents"]:
        if d["type"] in ("offset_account", "bank_statement") and d.get("parsed"):
            p = d["parsed"]
            accts.append({"who": " & ".join(d["owners"]) or "Owner to confirm", "account": p.get("account_masked"), "kind": "Offset" if d["type"] == "offset_account" else "Bank",
                          "closing": p.get("closing_balance"), "as_at": p.get("period_end"), "source": src(d)})
    g["accounts"] = latest_by(accts, lambda x: x["account"] or x["source"], "as_at")
    g["super"] = [{"who": owner(s), "fund": s.get("fund"), "product": s.get("product"), "balance": s.get("closing_balance"), "as_at": s.get("period_end"),
                   "no_insurance": s.get("no_insurance_in_super"), "beneficiary": s.get("beneficiary_nomination"), "source": src(s)}
                  for s in latest_by(f.get("super_statement", []), lambda x: x.get("member_masked") or x["file"], "period_end")]
    g["insurance"] = [{"who": owner(i), "insurer": i.get("insurer"), "policy": i.get("policy_number_masked"), "premium_monthly": i.get("premium_monthly"),
                       "premium_annual": i.get("premium_annual"), "covers": [c["line"] for c in i.get("cover_candidates", [])][:8],
                       "beneficiaries": i.get("beneficiaries"), "source": src(i)} for i in f.get("insurance_statement", [])]
    g["rental"] = latest_by([dict(r, who=owner(r)) for r in f.get("rental_statement", [])], lambda x: x.get("property") or x["file"], "statement_date")
    return g


# ----------------------------------------------------------------------------- Excel

def build_xlsx(facts, g, review):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    hdr_fill = PatternFill("solid", fgColor=NAVY)

    def sheet(name, headers, rows, widths=None):
        ws = wb.create_sheet(name[:31])
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(name=FONT, bold=True, color="FFFFFF")
            c.fill = hdr_fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for r in rows:
            ws.append(["" if v is None else v for v in r])
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = Font(name=FONT)
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                    c.number_format = "#,##0.00"
        for i, h in enumerate(headers):
            ws.column_dimensions[chr(65 + i)].width = (widths or {}).get(i, max(14, min(48, len(h) + 6)))
        ws.freeze_panes = "A2"
        return ws

    ws = wb.active
    ws.title = "Summary"
    ws.append(["Client documents read: %s" % facts["client"]])
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color=NAVY)
    scope = facts.get("scope") or {}
    for k, v in [("Generated", facts["generated"]), ("Reference date", facts["reference_date"]), ("Scope PDF", scope.get("source_pdf")),
                 ("Meeting date", scope.get("meeting_date")), ("Modules in scope", ", ".join(scope.get("modules") or [])),
                 ("Documents read", len(facts["documents"])), ("Open exceptions", sum(1 for e in facts["exceptions"] if not e.get("resolution"))),
                 ("Note", "Figures are as shown in the source documents. Raw transactions are not stored; the Budget sheet is a summary.")]:
        ws.append([k, v])
    for row in ws.iter_rows(min_row=2):
        row[0].font = Font(name=FONT, bold=True)
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 90

    sheet("Documents", ["File", "Type", "Owner", "Period start", "Period end", "Pages", "Flags"],
          [[d["file"], d["type"], ", ".join(d["owners"]), d.get("period_start"), d.get("period_end"), d["pages"], "; ".join(d["flags"])] for d in facts["documents"]], {0: 60, 6: 40})
    sheet("Income & tax", ["Who", "Source type", "Employer / year", "Position", "Annual salary / taxable income", "Gross YTD", "HELP repayment", "As at", "Source file"],
          [[i["who"], i["what"], i["employer"], i["position"], i["annual"], i["gross_ytd"], None, i["as_at"], i["source"]] for i in g["income"]] +
          [[t["who"], "Notice of assessment", t["year"], None, t["taxable_income"], None, t["help_repayment"], None, t["source"]] for t in g["tax"]], {8: 45})
    sheet("Loans & debts", ["Who", "Type", "Lender", "Account", "Balance owing", "Scheduled repayment", "Repayment type", "Loan expiry", "Linked offsets", "Arrears", "As at", "Source file"],
          [[l["who"], "Home loan", l["lender"], l["account"], l["balance"], l["repayment"], l["type"], l["expiry"], l["offsets"], l["arrears"], l["as_at"], l["source"]] for l in g["loans"]] +
          [[h["who"], "HELP / SSL", "ATO", None, (h["help"] or 0) + (h["ssl"] or 0), None, "HELP %s; SSL %s" % (money(h["help"], 2), money(h["ssl"], 2)), None, None, None, h["printed"], h["source"]] for h in g["help"]] +
          [[None, "Credit card (balance as printed)", "ANZ", c["card"], c["closing"], None, "Limit %s" % money(c["limit"]), None, None, None, c["as_at"], c["source"]] for c in g["cards"]], {11: 45})
    sheet("Accounts & super", ["Who", "Type", "Institution / product", "Account", "Balance", "As at", "Source file"],
          [[a["who"], a["kind"] + " account", None, a["account"], a["closing"], a["as_at"], a["source"]] for a in g["accounts"]] +
          [[s["who"], "Super", "%s %s" % (s["fund"] or "", s["product"] or ""), None, s["balance"], s["as_at"], s["source"]] for s in g["super"]], {6: 45})
    sheet("Insurance", ["Who", "Insurer", "Policy (masked)", "Premium / month", "Premium / year", "Cover lines found (verify)", "Beneficiaries", "Source file"],
          [[i["who"], i["insurer"], i["policy"], i["premium_monthly"], i["premium_annual"], "\n".join(i["covers"]),
            "; ".join("%s %s %s" % (b["name"], b["pct"], b["type"]) for b in (i["beneficiaries"] or [])), i["source"]] for i in g["insurance"]], {5: 60, 7: 45})
    sheet("Investment property", ["Who", "Agent", "Property", "Statement date", "Latest rent", "Rent period", "Total income", "Total expenses", "Paid to owner", "Source file"],
          [[r["who"], r.get("agent"), r.get("property"), r.get("statement_date"), r.get("latest_rent_amount"), " to ".join(r.get("latest_rent_period") or []), r.get("total_income"),
            r.get("total_expenses"), r.get("distributed_to_owner"), src(r)] for r in g["rental"]], {9: 45})
    b = facts.get("budget")
    if b:
        rows = [[c, v["kind"], v["total"], v["monthly_avg"]] for c, v in b["categories"].items()]
        sheet("Budget", ["Category", "Kind", "Total in statements", "Monthly average"], rows, {0: 40})
        ws = wb["Budget"]
        ws.append([])
        for k in ("monthly_income_in_statements", "monthly_spending", "monthly_debt_service_in_statements", "monthly_surplus_before_debt_service", "monthly_surplus_after_debt_service"):
            ws.append([k.replace("_", " ").capitalize(), "", "", b[k]])
        ws.append([b["method"]])
        sheet("Budget accounts", ["Account / card", "Type", "Months covered", "From", "To", "Transactions"], [[a["label"], a["type"], a["months"], a["period"][0], a["period"][1], a["txn_count"]] for a in b["accounts"]])
        sheet("Large items", ["Date", "Description", "Amount", "Category", "Account"], [[x["date"], x["description"], x["amount"], x["category"], x["account"]] for x in b["large_items"]], {1: 50})
        sheet("To categorise", ["Merchant group", "Total", "Count"], [[m["merchant_key"], m["total"], m["count"]] for m in b["uncategorised_merchants"]], {0: 50})
    sheet("Checklist", ["Module", "Requested", "Status", "Detail", "Documents"], [[c["module"], c["requested"], c["status"], c["detail"], "\n".join(c["documents"])] for c in facts["checklist"]], {1: 55, 3: 50, 4: 50})
    res = {r["match"].lower(): r["resolution"] for r in review.get("resolved", [])}
    sheet("Exceptions", ["Severity", "Document / area", "Issue", "Resolution"],
          [[e["severity"], e["doc"], e["issue"], next((v for k, v in res.items() if k in e["issue"].lower()), "")] for e in sorted(facts["exceptions"], key=lambda e: ["critical", "material", "minor", "info"].index(e["severity"]))], {1: 45, 2: 90, 3: 40})
    return wb


# ----------------------------------------------------------------------------- Word

def _doc():
    from docx import Document
    from docx.shared import Pt
    d = Document()
    st = d.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(10)
    return d


def _heading(d, text, level=1):
    from docx.shared import Pt, RGBColor
    p = d.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    r.font.name = FONT
    r.font.size = Pt({0: 18, 1: 13, 2: 11}[level])
    r.font.color.rgb = RGBColor.from_string(NAVY if level < 2 else MAGENTA)
    return p


def _table(d, headers, rows, widths=None):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    t = d.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.size = Pt(9)
        r.font.name = FONT
        r.font.color.rgb = RGBColor(255, 255, 255)
        tcPr = c._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), NAVY)
        tcPr.append(shd)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            r = cells[i].paragraphs[0].add_run("" if v is None else str(v))
            r.font.size = Pt(9)
            r.font.name = FONT
    d.add_paragraph()
    return t


def _para(d, text, italic=False):
    p = d.add_paragraph()
    r = p.add_run(text)
    r.italic = italic
    r.font.name = FONT
    return p


def months_by_label(b):
    out = collections.OrderedDict()
    for a in b["accounts"]:
        out[a["label"]] = out.get(a["label"], 0.0) + a["months"]
    return out


def months_by_label(b):
    out = collections.OrderedDict()
    for a in b["accounts"]:
        out[a["label"]] = out.get(a["label"], 0.0) + a["months"]
    return out


def open_exceptions(facts, review, severities=("critical", "material")):
    res = [r["match"].lower() for r in review.get("resolved", [])]
    return [e for e in facts["exceptions"] if e["severity"] in severities and not any(m in e["issue"].lower() for m in res)]


def build_kyc(facts, g, review):
    d = _doc()
    _heading(d, "Supporting documents reviewed: %s" % facts["client"], 0)
    _para(d, "Prepared %s from the documents in the client folder. Figures are as shown in the documents named; where a figure could not be confirmed it says so." % facts["generated"][:10], italic=True)
    scope = facts.get("scope") or {}
    _heading(d, "Scope")
    _para(d, "Modules in scope (scoping notes %s): %s." % (scope.get("meeting_date") or "", ", ".join(scope.get("modules") or []) or "not found"))
    _heading(d, "Documents received")
    by = collections.Counter(x["type"] for x in facts["documents"] if x["type"] not in ("scope_notes",))
    _para(d, "%d documents read: %s." % (sum(by.values()), "; ".join("%d %s" % (n, t.replace("_", " ")) for t, n in by.most_common())))
    _heading(d, "Income")
    for i in g["income"]:
        _para(d, "%s: %s%s%s. Annual salary shown %s; gross year to date %s (pay date %s). Source: %s." % (i["who"], i["position"] or "employee", " at " if i["employer"] else "", i["employer"] or "", money(i["annual"]), money(i["gross_ytd"]), i["as_at"], i["source"]))
    for t in g["tax"]:
        _para(d, "%s: taxable income %s for the year ended %s; compulsory HELP repayment %s. Source: %s." % (t["who"], money(t["taxable_income"]), t["year"], money(t["help_repayment"], 2), t["source"]))
    for r in g["rental"]:
        _para(d, "Rental (%s): latest rent %s for %s; agent paid %s to the owner in the latest statement. Source: %s." % (r.get("property") or "property", money(r.get("latest_rent_amount")), " to ".join(r.get("latest_rent_period") or []), money(r.get("distributed_to_owner"), 2), src(r)))
    _heading(d, "Debts")
    for l in g["loans"]:
        _para(d, "%s home loan %s: balance owing %s, scheduled repayment %s, %s, expiry %s, %s linked offset account(s), as at %s. Source: %s." % (l["lender"] or "", l["account"], money(l["balance"], 2), money(l["repayment"], 2), l["type"] or "repayment type not stated", l["expiry"], l["offsets"], l["as_at"], l["source"]))
    for h in g["help"]:
        _para(d, "%s: HELP balance %s; Student Start-up Loan %s (ATO online services, %s)." % (h["who"], money(h["help"], 2), money(h["ssl"], 2), h["printed"]))
    for c in g["cards"]:
        _para(d, "Credit card %s: limit %s; balance as printed %s (%s). Source: %s." % (c["card"], money(c["limit"]), money(c["closing"], 2), c["as_at"], c["source"]))
    _heading(d, "Cash and super")
    for a in g["accounts"]:
        _para(d, "%s account %s (%s): %s at %s." % (a["kind"], a["account"], a["who"], money(a["closing"], 2), a["as_at"]))
    for s in g["super"]:
        _para(d, "%s: %s %s, %s at %s%s." % (s["who"], s["fund"] or "super fund", (s["product"] or "").strip(), money(s["balance"], 2), s["as_at"], "; no insurance held in this fund per the statement" if s["no_insurance"] else ""))
    _heading(d, "Insurance")
    for i in g["insurance"]:
        _para(d, "%s: %s policy %s%s. Cover lines found in the document (verify each against it):" % (i["who"], i["insurer"] or "insurer not identified", i["policy"] or "", ", premium %s a month" % money(i["premium_monthly"], 2) if i["premium_monthly"] else ""))
        for c in i["covers"][:6]:
            d.add_paragraph(c, style="List Bullet")
    b = facts.get("budget")
    if b:
        _heading(d, "Cash flow shown by the statements")
        _para(d, "From the bank and card statements received (%s): average monthly income deposits %s, average monthly spending %s (excluding transfers between the client's accounts and loan repayments), average monthly loan repayments shown %s. These cover only the accounts provided, so they may not be the whole household position." % (
            ", ".join("%s %.1f months" % (k, v) for k, v in months_by_label(b).items()), money(b["monthly_income_in_statements"]), money(b["monthly_spending"]), money(b["monthly_debt_service_in_statements"])))
    _heading(d, "To confirm with the client")
    for e in open_exceptions(facts, review):
        d.add_paragraph("%s: %s" % (e["doc"].split("/")[-1], e["issue"]), style="List Bullet")
    for n in review.get("notes", []):
        d.add_paragraph(n, style="List Bullet")
    return d


def build_soa_tables(facts, g, review):
    d = _doc()
    _heading(d, "SOA fact-find tables: %s" % facts["client"], 0)
    _para(d, "Each row names its source document. Values are as shown in the documents; blank or 'Not found' means the document did not show it.", italic=True)
    _heading(d, "Income")
    _table(d, ["Who", "Source", "Amount", "As at", "Document"],
           [[i["who"], "Salary (payslip)", money(i["annual"]) + " a year", i["as_at"], i["source"]] for i in g["income"]] +
           [[t["who"], "Taxable income (NOA %s)" % t["year"], money(t["taxable_income"]), t["year"], t["source"]] for t in g["tax"]] +
           [[r["who"], "Rent, %s" % (r.get("property") or ""), money(r.get("latest_rent_amount")) + " per rent period", r.get("statement_date"), src(r)] for r in g["rental"]])
    _heading(d, "Liabilities")
    _table(d, ["Owner", "Debt", "Balance", "Repayment", "Detail", "As at", "Document"],
           [[l["who"], "Home loan %s" % l["account"], money(l["balance"], 2), money(l["repayment"], 2), "Expiry %s; %s offsets" % (l["expiry"], l["offsets"]), l["as_at"], l["source"]] for l in g["loans"]] +
           [[h["who"], "HELP / SSL", money((h["help"] or 0) + (h["ssl"] or 0), 2), "", "HELP %s; SSL %s" % (money(h["help"], 2), money(h["ssl"], 2)), h["printed"], h["source"]] for h in g["help"]] +
           [["Owner to confirm", "Credit card %s" % c["card"], money(c["closing"], 2) + " (as printed; confirm amount owing)", "", "Limit %s" % money(c["limit"]), c["as_at"], c["source"]] for c in g["cards"]])
    _heading(d, "Assets")
    _table(d, ["Owner", "Asset", "Value", "As at", "Document"],
           [[s["who"], ("Super: %s %s" % (s["fund"] or "", s["product"] or "")).strip(), money(s["balance"], 2), s["as_at"], s["source"]] for s in g["super"]] +
           [[a["who"], "%s account %s" % (a["kind"], a["account"]), money(a["closing"], 2), a["as_at"], a["source"]] for a in g["accounts"]])
    _para(d, "Property values: no valuation or estimate was received, so none is shown." if not any("valuation" == x["type"] for x in facts["documents"]) else "See valuation document(s).", italic=True)
    b = facts.get("budget")
    if b:
        _heading(d, "Living expenses shown by the statements (monthly average)")
        _table(d, ["Category", "Monthly average"], [[c, money(v["monthly_avg"])] for c, v in b["categories"].items() if v["kind"] == "spend"])
        _para(d, b["method"], italic=True)
    _heading(d, "Insurance in force")
    rows = []
    for i in g["insurance"]:
        rows.append([i["who"], i["insurer"], i["policy"], money(i["premium_monthly"], 2) if i["premium_monthly"] else "", "; ".join(i["covers"][:4]), i["source"]])
    _table(d, ["Who", "Insurer", "Policy", "Premium / month", "Cover lines found (verify)", "Document"], rows)
    return d


def build_checklist(facts, review):
    d = _doc()
    _heading(d, "Documents requested vs received: %s" % facts["client"], 0)
    _table(d, ["Module", "Requested", "Status", "Detail"], [[c["module"], c["requested"], c["status"].replace("_", " "), c["detail"]] for c in facts["checklist"]])
    _heading(d, "Exceptions")
    res = review.get("resolved", [])
    rows = []
    for e in sorted(facts["exceptions"], key=lambda e: ["critical", "material", "minor", "info"].index(e["severity"])):
        r = next((x["resolution"] for x in res if x["match"].lower() in e["issue"].lower()), "")
        rows.append([e["severity"], e["doc"].split("/")[-1], e["issue"], r])
    _table(d, ["Severity", "Document", "Issue", "Resolution"], rows)
    return d


def tagged(name, tag):
    """'KYC Note.docx' + 'Part 1 - 2026-11-04' -> 'KYC Note - Part 1 - 2026-11-04.docx'"""
    if not tag:
        return name
    base, ext = os.path.splitext(name)
    return "%s - %s%s" % (base, tag, ext)


def save_docx(doc, path):
    import io
    buf = io.BytesIO()
    doc.save(buf)
    atomic_write_bytes(buf.getvalue(), path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", required=True)
    ap.add_argument("--out-dir")
    ap.add_argument("--review")
    ap.add_argument("--tag", help="Appended to every output file name, e.g. \"Part 1 - 2026-11-04\", so a later run does not overwrite it")
    a = ap.parse_args()
    facts = json.load(open(a.facts, encoding="utf-8"))
    review = json.load(open(a.review, encoding="utf-8")) if a.review and os.path.exists(a.review) else {}
    out = a.out_dir or os.path.dirname(os.path.abspath(a.facts))
    os.makedirs(out, exist_ok=True)
    g = gather(facts)
    import io
    wb = build_xlsx(facts, g, review)
    buf = io.BytesIO()
    wb.save(buf)
    outputs = []
    p = os.path.join(out, tagged("Client Documents Data.xlsx", a.tag))
    atomic_write_bytes(buf.getvalue(), p)
    outputs.append(p)
    for name, doc in ((tagged("KYC Supporting Documents Note.docx", a.tag), build_kyc(facts, g, review)),
                      (tagged("SOA Fact-Find Tables.docx", a.tag), build_soa_tables(facts, g, review)),
                      (tagged("Documents Checklist.docx", a.tag), build_checklist(facts, review))):
        p = os.path.join(out, name)
        save_docx(doc, p)
        outputs.append(p)
    if a.tag:
        import shutil
        dest = os.path.join(out, tagged("facts.json", a.tag))
        shutil.copyfile(a.facts, dest)
        outputs.append(dest)
    else:
        outputs.append(os.path.abspath(a.facts))
    print(json.dumps({"outputs": outputs, "open_exceptions": len(open_exceptions(facts, review)), "generated": datetime.datetime.now().isoformat(timespec="seconds")}, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
