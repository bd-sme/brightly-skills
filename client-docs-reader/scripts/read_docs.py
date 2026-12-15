#!/opt/homebrew/bin/python3
"""
read_docs.py -- read every supporting document in a client folder and write facts.json.

Usage:
  read_docs.py --client-folder "<client folder>" [--scope scope.json] [--out-dir DIR]
               [--work-dir DIR] [--today YYYY-MM-DD] [--overrides category_overrides.json]
               [--render-scans]

Does, in order: discover files -> extract text (PDF/Word/Excel/CSV) -> classify -> parse
-> work out whose each document is -> check what was requested against what arrived ->
summarise bank/credit-card activity into a budget (transactions are held in memory only)
-> list exceptions for a human.

Writes <out-dir>/facts.json (default <client>/Brightly/client-docs/) and, in --work-dir
(default: system temp, NOT the client folder), the extracted text of each non-transactional
document for the agent to read. Prints a short JSON summary on stdout.
Exit 0 ok (including with exceptions); 2 on bad input.
"""
import argparse
import collections
import datetime
import hashlib
import json
import os
import re
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import cdr_lib as L  # noqa: E402
import cdr_parsers as P  # noqa: E402

SKIP_DIRS = {"brightly", "client-docs", "__pycache__", ".git"}
READ_EXT = {".pdf", ".docx", ".xlsx", ".xlsm", ".csv", ".tsv", ".txt", ".png", ".jpg", ".jpeg", ".doc", ".xls", ".zip"}
TXN_TYPES = {"bank_statement", "offset_account", "credit_card"}
STALE_DAYS = 90


def norm_name(s):
    return re.sub(r"[^a-z]", "", s.lower())


def discover(folder):
    out = []
    for root, dirs, files in os.walk(folder):
        dirs[:] = [d for d in dirs if d.lower() not in SKIP_DIRS]
        for f in sorted(files):
            if f.startswith(("~$", ".")):
                continue
            if os.path.splitext(f)[1].lower() in READ_EXT:
                out.append(os.path.join(root, f))
    return sorted(out)


def partner_list(scope, folder):
    if scope and scope.get("partners"):
        return scope["partners"]
    base = os.path.basename(folder.rstrip("/\\"))
    return [p.strip() for p in re.split(r"\s+&\s+|\s+and\s+", base) if p.strip()]


def owners_of(path, pages, partners, client_folder):
    hay = norm_name("\n".join(pages)[:8000])
    rel = norm_name(os.path.relpath(path, client_folder))
    found = []
    for p in partners:
        parts = p.split()
        first, last = norm_name(parts[0]), norm_name(parts[-1])
        # name match in the text (statements print "SURNAME, FIRST" or "First Middle Surname")
        if (first and last and first in hay and last in hay) or (first + last) in rel:
            found.append(p)
        elif last and last in hay and len(partners) > 1 and sum(1 for q in partners if norm_name(q.split()[-1]) == last) == 1:
            found.append(p)
    return found


def inspect_zip(path, rel, loose_names):
    """Archives are listed, never extracted. Report corrupt ones and any document that exists only inside."""
    import zipfile
    rec = {"id": doc_id(rel), "file": rel, "type": "archive", "pages": 0, "method": "zip-listing", "owners": [], "flags": ["archive_not_opened"],
           "modified": L.iso(file_date(path))}
    size = os.path.getsize(path)
    try:
        with zipfile.ZipFile(path) as zf:
            members = [i for i in zf.infolist() if not i.is_dir()]
            bad = zf.testzip()
    except Exception:
        hint = " Its size is exactly %s bytes (a power of two), which usually means the upload was cut off." % format(size, ",") if size and (size & (size - 1)) == 0 else ""
        rec["flags"].append("corrupt_archive")
        return rec, [{"severity": "material", "doc": rel, "issue": "Not a valid zip file, so its contents are unknown.%s Ask for it to be sent again." % hint}]
    if bad:
        rec["flags"].append("corrupt_archive")
        return rec, [{"severity": "material", "doc": rel, "issue": "Zip is damaged (first bad member: %s). Ask for it to be sent again." % bad}]
    names = [os.path.basename(i.filename) for i in members]
    only_inside = [n for n in names if n.lower() not in loose_names and not n.lower().endswith(".zip")]
    nested = [n for n in names if n.lower().endswith(".zip")]
    rec["archive_members"] = len(names)
    exc = []
    if only_inside:
        exc.append({"severity": "material", "doc": rel, "issue": "Zip holds %d document(s) not found loose in the folder (%s): extract them into the client folder so they are read." % (len(only_inside), ", ".join(only_inside[:6]))})
    else:
        exc.append({"severity": "info", "doc": rel, "issue": "Zip only repeats %d document(s) already in the folder; it was not read separately." % len(names)})
    for n in nested:
        exc.append({"severity": "info", "doc": rel, "issue": "Contains a nested zip (%s), listed above if it is also loose in the folder." % n})
    return rec, exc


def doc_id(path):
    return hashlib.sha1(path.encode("utf-8")).hexdigest()[:8]


def file_date(path):
    return datetime.date.fromtimestamp(os.path.getmtime(path))


def months_between(a, b):
    return max((b - a).days + 1, 1) / 30.4375


def build_budget(acct_docs, overrides, today):
    """acct_docs: [{id,label,kind,period_start,period_end,txns}] -> budget summary (no raw txns)."""
    # Overlapping statements repeat the same transactions, but one statement can also hold genuine
    # identical repeats (two equal purchases at the same shop on the same day). So each identical
    # transaction is counted as many times as it appears in any ONE statement, never summed across them.
    counted, accounts = collections.Counter(), []
    for d in acct_docs:
        ps, pe = d["period_start"], d["period_end"]
        if not (ps and pe):
            continue
        cat_tot = collections.defaultdict(float)
        kind_of = {}
        merchants = collections.defaultdict(lambda: [0.0, 0])
        large = []
        n = 0
        in_doc = collections.Counter()
        for t in d["txns"]:
            key = (d["account_key"], t["date"], t["desc"], round(t["amount"], 2), t["credit"])
            in_doc[key] += 1
            if in_doc[key] <= counted[key]:
                continue  # already counted from an overlapping statement
            counted[key] = in_doc[key]
            cat, kind = L.categorise(t["desc"], t["credit"], overrides)
            if t["credit"] and kind == "transfer":
                continue  # money moving between the client's own accounts/loans/cards: not income
            kind_of[cat] = kind
            cat_tot[cat] += t["amount"]
            n += 1
            if cat in ("Uncategorised", "Other deposits (unclassified)"):
                m = merchants[("in: " if t["credit"] else "out: ") + L.merchant_key(t["desc"])]
                m[0] += t["amount"]
                m[1] += 1
            if not t["credit"] and kind not in ("transfer", "debt") and t["amount"] >= 1500:
                large.append({"date": t["date"].isoformat(), "description": L.clean_desc(t["desc"])[:60], "amount": round(t["amount"], 2), "category": cat})
        months = months_between(ps, pe)
        accounts.append({"doc_id": d["id"], "label": d["label"], "type": d["kind"], "months": round(months, 2),
                         "period": [ps.isoformat(), pe.isoformat()], "txn_count": n,
                         "totals": {c: round(v, 2) for c, v in cat_tot.items()}, "kinds": kind_of,
                         "uncategorised": merchants, "large_items": large})
    # combine: each account is annualised on its own window, then summed
    comb = collections.defaultdict(lambda: {"total": 0.0, "monthly": 0.0, "kind": None})
    unc = collections.defaultdict(lambda: [0.0, 0])
    large_all = []
    for a in accounts:
        for c, v in a["totals"].items():
            k = a["kinds"][c]
            comb[c]["total"] += v
            comb[c]["monthly"] += v / a["months"]
            comb[c]["kind"] = k
        for k, (v, cnt) in a["uncategorised"].items():
            unc[k][0] += v
            unc[k][1] += cnt
        large_all += [dict(x, account=a["label"]) for x in a["large_items"]]
        a["uncategorised"] = {k: [round(v[0], 2), v[1]] for k, v in a["uncategorised"].items()}
    def msum(kind):
        return round(sum(v["monthly"] for v in comb.values() if v["kind"] == kind), 2)
    inc, spend, debt = msum("income"), msum("spend"), msum("debt")
    cats = {c: {"kind": v["kind"], "total": round(v["total"], 2), "monthly_avg": round(v["monthly"], 2)}
            for c, v in sorted(comb.items(), key=lambda kv: -kv[1]["monthly"])}
    return {
        "method": "Monthly average per account over its own statement window, then summed. Internal transfers and credit-card repayments are excluded; "
                  "card purchases are counted once, on the card. Raw transactions are not stored.",
        "monthly_income_in_statements": inc, "monthly_spending": spend, "monthly_debt_service_in_statements": debt,
        "monthly_surplus_before_debt_service": round(inc - spend, 2),
        "monthly_surplus_after_debt_service": round(inc - spend - debt, 2),
        "categories": cats, "accounts": [{k: v for k, v in a.items() if k not in ("kinds",)} for a in accounts],
        "uncategorised_merchants": sorted(({"merchant_key": k, "total": round(v[0], 2), "count": v[1]} for k, v in unc.items()), key=lambda x: -x["total"])[:30],
        "large_items": sorted(large_all, key=lambda x: -x["amount"])[:25],
    }


def month_coverage(docs):
    """Per account, the span of dates covered by the statements provided -> months."""
    by = collections.defaultdict(list)
    for d in docs:
        if d.get("period_start") and d.get("period_end"):
            by[d["account_key"]].append((datetime.date.fromisoformat(d["period_start"]), datetime.date.fromisoformat(d["period_end"]), d["label"]))
    out = {}
    for k, spans in by.items():
        spans.sort()
        merged = [list(spans[0][:2])]
        for a, b, _ in spans[1:]:
            if a <= merged[-1][1] + datetime.timedelta(days=3):
                merged[-1][1] = max(merged[-1][1], b)
            else:
                merged.append([a, b])
        longest = max(merged, key=lambda m: (m[1] - m[0]).days)
        out[k] = {"label": spans[0][2], "months_continuous": round(months_between(longest[0], longest[1]), 1),
                  "from": longest[0].isoformat(), "to": longest[1].isoformat(), "gaps": len(merged) - 1}
    return out


def check_requested(scope, req_map, docs, partners, today, coverage):
    """Compare what the scope tool says to request against what arrived."""
    rows = []
    modules = ["About the client"] + [m for m in scope.get("modules", []) if m in req_map["modules"] and m != "About the client"]
    for mod in modules:
        spec = req_map["modules"][mod]
        sec = (scope.get("sections") or {}).get(mod, {})
        lines = sec.get("document_lines", [])
        ticked = [l["text"] for l in lines if l["ticked"]]
        def nm(x):
            return re.sub(r"[^a-z0-9]", "", x.lower().replace("–", "-"))[:40]
        for item in spec["docs"]:
            wordings = {nm(x) for x in [item["text"]] + item.get("aliases", [])}
            requested = (not ticked) or any(nm(t) in wordings for t in ticked)
            if not requested:
                continue
            types = item["types"]
            got = [d for d in docs if d["type"] in types]
            status, detail = "received", ""
            if item.get("per_partner") and len(partners) > 1:
                have = set()
                for d in got:
                    have.update(d["owners"])
                missing = [p for p in partners if p not in have]
                if not got:
                    status = "missing"
                elif missing:
                    status, detail = "partial", "none found for: " + ", ".join(missing)
                mc = item.get("min_count")
                if mc and got and status != "missing":
                    for p in partners:
                        n = sum(1 for d in got if p in d["owners"])
                        if 0 < n < mc:
                            status, detail = "partial", (detail + "; " if detail else "") + "%s has %d of %d" % (p, n, mc)
            elif not got:
                status = "missing"
            elif item.get("min_count") and len(got) < item["min_count"]:
                status, detail = "partial", "%d of %d" % (len(got), item["min_count"])
            if item.get("min_months") and got:
                short = [v for v in coverage.values() if v["months_continuous"] + 0.15 < item["min_months"]]
                if item.get("coverage") == "main" and coverage:
                    # only the main everyday account needs the full window: met if any account has it
                    best = max(coverage.values(), key=lambda v: v["months_continuous"])
                    short = [] if best["months_continuous"] + 0.15 >= item["min_months"] else [best]
                    if not short and len(coverage) > 1:
                        detail = "main account %s has %.1f months; other accounts are covered by questions" % (best["label"], best["months_continuous"])
                if short:
                    status = "partial"
                    detail = "under %d months: %s" % (item["min_months"], "; ".join("%s %.1f" % (v["label"], v["months_continuous"]) for v in short))
            if item.get("per_partner") and status == "partial":
                for p in partners:
                    ans = " ".join(x["answer"] for x in (scope.get("partners_stated") or []) if p.split()[-1].lower() in x["answer"].lower())
                    if re.search(r"sole trader|self.?employed|contractor|business owner", ans, re.I) and "payslip" in types and p in detail:
                        detail += " (%s is a sole trader per meeting notes: ask for BAS/accountant income summary instead of payslips)" % p
            stale = [d["file"] for d in got if d.get("stale")]
            if stale and status == "received":
                status, detail = "stale", "older than %d days: %s" % (STALE_DAYS, "; ".join(stale[:3]))
            if status == "missing" and item.get("optional"):
                status = "not_received_optional"
            rows.append({"module": mod, "requested": item["text"], "status": status, "detail": detail,
                         "documents": [d["file"] for d in got], "optional": bool(item.get("optional"))})
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--client-folder", required=True)
    ap.add_argument("--scope")
    ap.add_argument("--out-dir")
    ap.add_argument("--work-dir")
    ap.add_argument("--today")
    ap.add_argument("--overrides")
    ap.add_argument("--render-scans", action="store_true")
    a = ap.parse_args()
    cf = a.client_folder
    if not os.path.isdir(cf):
        print(json.dumps({"error": "client folder not found", "path": cf}))
        return 2
    today = datetime.date.fromisoformat(a.today) if a.today else datetime.date.today()
    here = os.path.dirname(os.path.abspath(__file__))
    scope = {}
    if a.scope and os.path.exists(a.scope):
        scope = json.load(open(a.scope, encoding="utf-8"))
    else:
        import read_scope
        pdf = read_scope.find_scope_pdf(cf)
        if pdf:
            try:
                scope = read_scope.parse_scope(pdf)
            except ValueError as e:
                scope = {"flags": [str(e)]}
    req_map = json.load(open(os.path.join(here, "..", "references", "doc_requirements.json"), encoding="utf-8"))
    overrides = json.load(open(a.overrides, encoding="utf-8")) if a.overrides and os.path.exists(a.overrides) else {}
    out_dir = a.out_dir or os.path.join(cf, "Brightly", "client-docs")
    work = a.work_dir or os.path.join(tempfile.gettempdir(), "cdr_" + re.sub(r"\W+", "_", os.path.basename(cf)))
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(work, exist_ok=True)
    partners = partner_list(scope, cf)

    documents, facts, exceptions, acct_docs, seen_hash = [], collections.defaultdict(list), [], [], {}
    all_paths = discover(cf)
    loose_names = {os.path.basename(p).lower() for p in all_paths if not p.lower().endswith(".zip")}
    for path in all_paths:
        rel = os.path.relpath(path, cf)
        if path.lower().endswith(".zip"):
            rec, exc = inspect_zip(path, rel.replace("\\", "/"), loose_names)
            documents.append(rec)
            exceptions.extend(exc)
            continue
        ex = L.extract(path)
        pages, flags = ex["pages"], list(ex["flags"])
        typ = L.classify(path, pages) if pages else ("image" if os.path.splitext(path)[1].lower() in (".png", ".jpg", ".jpeg") else "other")
        if typ == "bank_statement" and "offset" in os.path.basename(path).lower():
            typ = "offset_account"
        did = doc_id(rel)
        h = hashlib.sha1(open(path, "rb").read()).hexdigest()
        rec = {"id": did, "file": rel.replace("\\", "/"), "type": typ, "pages": len(pages), "method": ex["method"],
               "owners": owners_of(path, pages, partners, cf) if pages else [], "flags": flags, "modified": L.iso(file_date(path))}
        if h in seen_hash:
            rec["flags"].append("duplicate_of:" + seen_hash[h])
            exceptions.append({"severity": "minor", "doc": rec["file"], "issue": "Exact duplicate of %s" % seen_hash[h]})
            documents.append(rec)
            continue
        seen_hash[h] = rec["file"]
        if "password_protected" in flags:
            exceptions.append({"severity": "material", "doc": rec["file"], "issue": "Password-protected: ask the client for an unlocked copy or the password."})
        if ex["scanned_pages"]:
            exceptions.append({"severity": "material", "doc": rec["file"], "issue": "Pages %s have no text layer (scanned). Read them visually%s." % (ex["scanned_pages"], "" if not a.render_scans else " (rendered to " + work + ")")})
            if a.render_scans:
                L.render_pages(path, ex["scanned_pages"], os.path.join(work, "scans"))
        if "garbled_text_layer" in flags:
            exceptions.append({"severity": "minor", "doc": rec["file"], "issue": "Text layer has doubled glyphs; figures read by pattern, verify against the document."})
        if typ in ("image",) or any(f.startswith("image_file") for f in flags):
            exceptions.append({"severity": "minor", "doc": rec["file"], "issue": "Image file, not read automatically: view it and note anything relevant."})
        if typ == "other" and pages:
            exceptions.append({"severity": "minor", "doc": rec["file"], "issue": "Not recognised as a requested document type: read the extracted text and classify it by hand."})
        parser = P.PARSERS.get(typ)
        parsed = None
        if parser and pages:
            try:
                parsed = parser(pages)
            except Exception as e:  # a bad layout must not kill the run
                exceptions.append({"severity": "material", "doc": rec["file"], "issue": "Parser failed (%s): read the text instead." % type(e).__name__})
        txns = parsed.pop("_txns", None) if parsed else None
        if parsed:
            rec["period_start"] = parsed.get("period_start")
            rec["period_end"] = parsed.get("period_end") or parsed.get("pay_date") or parsed.get("statement_date")
            for n in parsed.get("notes", []):
                if typ not in ("insurance_statement",):
                    exceptions.append({"severity": "minor" if "indicative" in n else "material", "doc": rec["file"], "issue": n})
            rec["parsed"] = parsed
            facts[typ].append(dict(parsed, doc_id=did, file=rec["file"], owners=rec["owners"]))
        if txns is not None:
            label = (parsed.get("account_masked") or parsed.get("card_masked") or rec["file"])
            rec["account_key"] = "%s:%s" % (typ if typ == "credit_card" else "bank", label)
            rec["label"] = "%s %s" % ("Card" if typ == "credit_card" else "Account", label)
            acct_docs.append({"id": did, "label": rec["label"], "kind": typ, "account_key": rec["account_key"],
                              "period_start": L.parse_date(parsed.get("period_start")) if parsed.get("period_start") else None,
                              "period_end": L.parse_date(parsed.get("period_end")) if parsed.get("period_end") else None, "txns": txns})
        if parsed and typ == "super_statement" and pages:
            # the member is named at the top; later pages name spouses/beneficiaries
            head_owners = owners_of(path, [pages[0][:1200]], partners, cf)
            if head_owners:
                rec["owners"] = head_owners
                facts[typ][-1]["owners"] = head_owners
        if parsed and typ == "insurance_statement" and parsed.get("life_insured"):
            li = norm_name(parsed["life_insured"])
            rec["owners"] = [p for p in partners if norm_name(p.split()[0]) in li and norm_name(p.split()[-1]) in li] or rec["owners"]
            facts[typ][-1]["owners"] = rec["owners"]
        if pages and not rec["owners"] and typ in ("credit_card", "bank_statement", "offset_account", "home_loan", "payslip", "super_statement", "insurance_statement", "noa"):
            exceptions.append({"severity": "minor", "doc": rec["file"], "issue": "Could not tell whose this is (no client name in the document): confirm the owner."})
        # group key used to decide which document is the latest of its kind
        if parsed:
            rec["group"] = "|".join([typ, str(parsed.get("account_masked") or parsed.get("card_masked") or parsed.get("property") or parsed.get("member_masked") or ",".join(rec["owners"]))])
        # text for the agent (not for transaction documents unless the parse failed)
        if pages and (typ not in TXN_TYPES or not txns):
            with open(os.path.join(work, did + "_" + re.sub(r"\W+", "_", os.path.basename(path))[:60] + ".txt"), "w", encoding="utf-8") as f:
                f.write("\n\f\n".join(pages))
            rec["text_file"] = os.path.join(work, os.path.basename(f.name))
        documents.append(rec)

    # age: only the latest document of each kind (same account/card/property/person) can be stale
    latest = {}
    for d in documents:
        end = L.parse_date(d.get("period_end")) if d.get("period_end") else None
        if end and d.get("group") and (d["group"] not in latest or end > latest[d["group"]][0]):
            latest[d["group"]] = (end, d)
    for end, d in latest.values():
        if d["type"] in ("bank_statement", "offset_account", "credit_card", "payslip", "home_loan", "rental_statement") and (today - end).days > STALE_DAYS:
            d["stale"] = True
            exceptions.append({"severity": "minor", "doc": d["file"], "issue": "Latest %s for this %s ends %s, more than %d days old: ask for a current one." % (d["type"].replace("_", " "), "account" if d["type"] != "payslip" else "person", end.isoformat(), STALE_DAYS)})
    # linked offsets vs offset statements received
    n_off = len({d.get("account_key") for d in documents if d["type"] in ("offset_account", "bank_statement") and d.get("account_key")})
    for d in documents:
        n = (d.get("parsed") or {}).get("linked_offset_accounts")
        if d["type"] == "home_loan" and n and n > n_off and d.get("group") in latest and latest[d["group"]][1] is d:
            exceptions.append({"severity": "material", "doc": d["file"], "issue": "The loan has %d linked offset account(s); statements were received for %d account(s). Ask for the rest (offset balances change the interest cost and the cash-flow picture)." % (n, n_off)})
    # debts the client named at meeting 1 vs loan accounts received
    debts = re.findall(r"^([A-Za-z][^\n$]*?)\s+-\s+\$([\d,]+(?:\.\d{2})?)", (scope.get("sections") or {}).get("Mortgage and debt", {}).get("notes_text", ""), re.M)
    if debts:
        got = sorted({(d.get("parsed") or {}).get("account_masked") or d["file"] for d in documents if d["type"] == "home_loan"})
        exceptions.append({"severity": "material", "doc": "Mortgage and debt", "issue": "Client named %d debt(s) at meeting 1 (%s). Loan statements received for %d account(s) (%s). Confirm every named debt has a current statement and the balances agree." % (len(debts), "; ".join("%s $%s" % (a.strip(), b) for a, b in debts), len(got), ", ".join(got) or "none")})
    coverage = month_coverage([d for d in documents if d.get("account_key") and d.get("period_start")])
    for k, v in coverage.items():
        if v["gaps"]:
            exceptions.append({"severity": "material", "doc": v["label"], "issue": "Statement gap(s) inside the period provided: %s to %s." % (v["from"], v["to"])})
    budget = build_budget(acct_docs, overrides, today) if acct_docs else None
    if budget and budget["uncategorised_merchants"]:
        top = sum(m["total"] for m in budget["uncategorised_merchants"])
        exceptions.append({"severity": "info", "doc": "budget", "issue": "%d merchant group(s), $%s, are uncategorised: review budget.uncategorised_merchants and supply category_overrides.json." % (len(budget["uncategorised_merchants"]), format(round(top), ","))})
    # payslip deposit accounts vs statements provided
    have_accts = {re.sub(r"\D", "", a_["label"].split()[-1]) for a_ in acct_docs}
    for d in documents:
        if d["type"] == "payslip" and d.get("text_file"):
            txt = open(d["text_file"], encoding="utf-8").read()
            pairs = re.findall(r"BSB:?\s*(\d{3}-\d{3})\s*Account:?\s*(\d+)", txt)
            miss = [b + " " + n for b, n in pairs if L.mask_id(n) and not any(h.endswith(n[-4:]) for h in have_accts if h)]
            if miss:
                exceptions.append({"severity": "material", "doc": d["file"], "issue": "Payslip pays into account(s) %s with no statement provided, so salary may be missing from the budget." % ", ".join(L.mask_id(m.split()[-1]) or m for m in miss)})
    checklist = check_requested(scope, req_map, documents, partners, today, coverage) if scope.get("modules") else []
    if not scope.get("modules"):
        exceptions.append({"severity": "critical", "doc": "scope", "issue": "No scope PDF found/readable: the requested-vs-received check was skipped. Save the Scope Price Check page as PDF into the client's Scope folder."})
    for c in checklist:
        if c["status"] in ("missing", "partial", "stale"):
            exceptions.append({"severity": "material" if not c["optional"] else "minor", "doc": c["module"], "issue": ("%s: %s %s" % (c["requested"], c["status"], c["detail"])).strip()})

    result = {
        "generated": datetime.datetime.now().isoformat(timespec="seconds"), "reference_date": today.isoformat(),
        "client": scope.get("client") or os.path.basename(cf), "partners": partners,
        "scope": {k: scope.get(k) for k in ("source_pdf", "meeting_date", "modules", "fee_headline", "super_balance_for_pricing")},
        "meeting_notes": {k: {"notes_text": v["notes_text"], "follow_up_call": v["follow_up_call"]} for k, v in (scope.get("sections") or {}).items()},
        "documents": documents, "facts": facts, "budget": budget, "statement_coverage": coverage,
        "checklist": checklist, "exceptions": exceptions, "work_dir": work,
    }
    with open(os.path.join(out_dir, "facts.json"), "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False, default=str)
    summary = {"facts_json": os.path.join(out_dir, "facts.json"), "work_dir": work, "documents": len(documents),
               "by_type": dict(collections.Counter(d["type"] for d in documents)),
               "exceptions": collections.Counter(e["severity"] for e in exceptions),
               "checklist": dict(collections.Counter(c["status"] for c in checklist))}
    print(json.dumps(summary, indent=2, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main())
