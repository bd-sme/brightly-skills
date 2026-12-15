#!/opt/homebrew/bin/python3
"""
cdr_lib.py -- shared readers, classifier and parsers for client-docs-reader.

Everything here is deterministic. It never invents a value: a field it cannot find
is None, and the caller turns gaps into exceptions for a human. Transactions are held
in memory only and are never written to disk (privacy: summarise, no raw transactions).
"""
import datetime
import logging
import os
import re

logging.disable(logging.CRITICAL)  # pdfplumber/pdfminer FontBBox noise

MONEY = r"-?\$?\s?\d{1,3}(?:,\d{3})*(?:\.\d{2})|-?\$?\s?\d+\.\d{2}"
_money_re = re.compile(r"-?\$?\s?\d{1,3}(?:,\d{3})+(?:\.\d{2})?|-?\$?\s?\d+\.\d{2}|-?\$?\s?\d+")


def to_num(s):
    """'$1,234.50' / '-1,234.50' / '1,234.50 DR' -> float, else None."""
    if s is None:
        return None
    t = str(s).replace("$", "").replace(",", "").replace(" ", "").strip()
    neg = t.startswith("-") or t.startswith("(")
    t = t.strip("-()+")
    t = re.sub(r"(DR|CR)$", "", t)
    try:
        v = float(t)
    except ValueError:
        return None
    return -v if neg else v


def mask_id(s, keep=4):
    """Mask an account/member/TFN style number to its last `keep` digits."""
    digits = re.sub(r"\D", "", str(s or ""))
    if not digits:
        return None
    return "*" * max(len(digits) - keep, 0) + digits[-keep:]


# ----------------------------------------------------------------------------- extraction

def _garbled(text):
    """Doubled-glyph text ('JJuunnee 22002266') -- a PDF font quirk. True when most
    letters repeat their neighbour."""
    letters = re.findall(r"[A-Za-z0-9]{3,}", text)
    if len(letters) < 10:
        return False
    doubled = sum(1 for w in letters if len(w) % 2 == 0 and all(w[i] == w[i + 1] for i in range(0, len(w), 2)))
    return doubled / len(letters) > 0.25


def extract_pdf(path):
    flags, pages, has_img = [], [], []
    try:
        import pdfplumber
    except ImportError:
        return {"pages": [], "flags": ["pdfplumber not installed"], "method": "none", "scanned_pages": []}
    try:
        with pdfplumber.open(path) as pdf:
            for pg in pdf.pages:
                pages.append(pg.extract_text() or "")
                has_img.append(bool(pg.images))
    except Exception as e:  # encrypted, corrupt
        msg = str(e).lower()
        if "password" in msg or "encrypt" in msg:
            return {"pages": [], "flags": ["password_protected"], "method": "none", "scanned_pages": []}
        flags.append("unreadable: %s" % type(e).__name__)
        return {"pages": [], "flags": flags, "method": "none", "scanned_pages": []}
    scanned = [i + 1 for i, t in enumerate(pages) if len(t.strip()) < 40 and has_img[i]]
    if scanned:
        flags.append("no_text_layer_pages:" + ",".join(map(str, scanned)))
    joined = "\n".join(pages)
    if _garbled(joined):
        flags.append("garbled_text_layer")
    return {"pages": pages, "flags": flags, "method": "pdfplumber", "scanned_pages": scanned}


def render_pages(path, pages, out_dir, dpi=130):
    """Render PDF pages to PNG so a vision-capable agent can read scanned pages."""
    try:
        import fitz
    except ImportError:
        return []
    os.makedirs(out_dir, exist_ok=True)
    outs = []
    doc = fitz.open(path)
    for n in pages:
        pix = doc[n - 1].get_pixmap(dpi=dpi)
        p = os.path.join(out_dir, "%s_p%d.png" % (os.path.splitext(os.path.basename(path))[0], n))
        pix.save(p)
        outs.append(p)
    return outs


def extract_docx(path):
    try:
        import docx
    except ImportError:
        return {"pages": [], "flags": ["python-docx not installed"], "method": "none", "scanned_pages": []}
    try:
        d = docx.Document(path)
    except Exception as e:
        return {"pages": [], "flags": ["unreadable: %s" % type(e).__name__], "method": "none", "scanned_pages": []}
    parts = [p.text for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        for row in t.rows:
            cells = []
            for c in row.cells:
                if c.text.strip() and c.text.strip() not in cells:
                    cells.append(c.text.strip())
            if cells:
                parts.append(" | ".join(cells))
    return {"pages": ["\n".join(parts)], "flags": [], "method": "python-docx", "scanned_pages": []}


def extract_xlsx(path, max_rows=400):
    try:
        import openpyxl
    except ImportError:
        return {"pages": [], "flags": ["openpyxl not installed"], "method": "none", "scanned_pages": []}
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        except Exception as e:
            return {"pages": [], "flags": ["unreadable: %s" % type(e).__name__], "method": "none", "scanned_pages": []}
        pages = []
        for ws in wb.worksheets:
            rows = []
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i >= max_rows:
                    rows.append("... (truncated at %d rows)" % max_rows)
                    break
                cells = [str(c) for c in row if c not in (None, "")]
                if cells:
                    rows.append(" | ".join(cells))
            pages.append("[sheet: %s]\n%s" % (ws.title, "\n".join(rows)))
    return {"pages": pages, "flags": [], "method": "openpyxl", "scanned_pages": []}


def extract_csv(path):
    try:
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            return {"pages": [f.read()], "flags": [], "method": "csv", "scanned_pages": []}
    except OSError as e:
        return {"pages": [], "flags": ["unreadable: %s" % type(e).__name__], "method": "none", "scanned_pages": []}


def extract(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return extract_pdf(path)
    if ext in (".docx",):
        return extract_docx(path)
    if ext in (".xlsx", ".xlsm"):
        return extract_xlsx(path)
    if ext in (".csv", ".tsv", ".txt"):
        return extract_csv(path)
    if ext in (".png", ".jpg", ".jpeg", ".heic"):
        return {"pages": [], "flags": ["image_file: needs a visual read"], "method": "none", "scanned_pages": []}
    if ext in (".doc", ".xls"):
        return {"pages": [], "flags": ["legacy_office_format: save as .docx/.xlsx"], "method": "none", "scanned_pages": []}
    return {"pages": [], "flags": ["unsupported_type:" + ext], "method": "none", "scanned_pages": []}


# ----------------------------------------------------------------------------- classification

# Content signatures are matched on the whitespace-squashed, lower-cased text, because some
# PDFs print words with no spaces. Each rule: (type, all_of, any_of). First match wins.
_SIGS = [
    ("scope_notes", ["scopingnotesandfeecomparison"], []),
    ("noa", ["noticeofassessment"], []),
    ("tax_return", [], ["individualtaxreturn", "incometaxreturn2"]),
    ("help_balance", ["highereducationloanprogram(help)"], []),
    ("entity_financials", [], ["trusttaxreturn", "companytaxreturn", "balancesheet", "beneficiaryaccounts"]),
    ("payslip", ["payperiod", "netpay"], []),
    ("payslip", [], ["payadvice"]),
    ("rental_statement", ["distributionoffunds", "totalincome"], []),
    ("rental_statement", [], ["foliosummary", "statementforaccount:", "ownerstatement"]),
    ("rental_statement", ["taxinvoice", "statement#"], []),
    ("credit_card", ["creditlimit", "minimumpayment"], []),
    ("home_loan", ["scheduledrepayment"], ["homeloanaccountno", "rocketstatement"]),
    ("home_loan", ["loannumber", "maturitydate"], []),
    ("home_loan", ["transactionslist", "contractno"], []),
    ("insurance_statement", [], ["lifeinsured:", "policyanniversary", "suminsured", "policyschedule", "certificateofcover"]),
    ("super_statement", [], ["benefitstatement", "uniquesuperannuationidentifier", "accountsummary1july", "yourclosingbalance", "supersnapshot", "superannuationstatement", "yourannualstatement"]),
    ("valuation", [], ["propertyvaluation", "valuationreport", "estimatedvalue", "rpdata", "corelogic"]),
    ("depreciation", ["depreciation", "schedule"], []),
    ("purchase_contract", [], ["contractofsale", "settlementstatement", "statementofadjustments"]),
    ("rates_strata_insurance", [], ["councilrates", "stratalevy", "landlordinsurance", "ratesnotice"]),
    ("school_fees", [], ["feeschedule", "tuitionfee", "schoolfees"]),
    ("bond_statement", [], ["educationbond", "investmentbond"]),
    ("holdings_statement", [], ["holdingsstatement", "portfoliovaluation", "chessholding", "holdingbalance"]),
    ("will_poa", [], ["lastwillandtestament", "powerofattorney"]),
    ("centrelink", [], ["servicesaustralia", "centrelinkpaymentsummary"]),
    ("bank_statement", [], ["bsbaccountnumber", "transactiondescriptiondebit", "datetransactiondescription",
                            "datetransactiondetailsamountbalance", "transactionsummaryv"]),  # last two: CommBank Transaction Summary
]
_NAME_HINTS = [
    ("fact_finder", r"fact\s*find"), ("noa", r"\bnoa\b|notice of assessment"), ("tax_return", r"tax return"),
    ("payslip", r"pay\s*slip"), ("help_balance", r"\bhelp\b"), ("credit_card", r"\bcc\b|credit card"),
    ("home_loan", r"mortgage|home loan|equity release|loan statement"), ("offset_account", r"offset|redraw"),
    ("insurance_statement", r"metlife|policy|insurance"), ("super_statement", r"super"),
    ("valuation", r"valuation"), ("depreciation", r"depreciation"), ("will_poa", r"\bwill\b|\bpoa\b|power of attorney"),
    ("school_fees", r"school|fee schedule"), ("budget", r"budget"), ("centrelink", r"centrelink"),
    ("rental_statement", r"residential_statement|rental"), ("payslip", r"pay[_ ]advice"),
    ("rates_strata_insurance", r"rates|strata|landlord"), ("bank_statement", r"statement"),
]


def classify(path, pages):
    name = os.path.basename(path).lower()
    squash = re.sub(r"\s+", "", " ".join(pages)[:12000].lower())
    parent = os.path.basename(os.path.dirname(path)).lower()
    if name.endswith((".xlsx", ".xlsm")) and (re.search(r"fact\s*find", name + " " + parent) or "[sheet: fact finder]" in " ".join(pages)[:20000].lower()):
        return "fact_finder"
    # the paraplanner's own call/meeting records quote other documents (tax, depreciation...), so they are
    # recognised by name first and never typed by their content
    if re.search(r"conversation notes|scoping call|call_(in|out)bound|\btranscript\b|meeting notes", name):
        return "call_notes"
    for typ, all_of, any_of in _SIGS:
        if (all_of or any_of) and all(x in squash for x in all_of) and (not any_of or any(x in squash for x in any_of)):
            if typ == "bank_statement" and re.search(r"offset|redraw", name):
                return "offset_account"
            return typ
    for typ, rx in _NAME_HINTS:
        if re.search(rx, name):
            return typ
    if os.path.splitext(name)[1] in (".png", ".jpg", ".jpeg"):
        return "image"
    return "other"


# ----------------------------------------------------------------------------- helpers

def find(pages, pattern, flags=re.I | re.S, group=1):
    """First regex hit across pages -> (value, page_no) or (None, None)."""
    for i, t in enumerate(pages):
        m = re.search(pattern, t, flags)
        if m:
            return (m.group(group) if group is not None else m.group(0)), i + 1
    return None, None


def money_after(pages, label_pattern):
    """Number following a label, e.g. money_after(p, r'Net Pay') -> (value, page).
    A leading '+'/'-' (statement summaries print 'Total Debits - $1.00') is ignored: the
    label says which way the money moved, so the value is returned unsigned unless the
    number itself carries a '-' immediately before the digits/dollar sign."""
    v, pg = find(pages, label_pattern + r"[^\d$\n]{0,30}?([+\-]?\s?\$?\s?\d[\d,]*\.?\d*)")
    if v is None:
        return None, None
    return to_num(re.sub(r"^[+\-]\s+", "", v.strip())), pg


def parse_date(s):
    if not s:
        return None
    s = s.strip()
    fmts = ["%d/%m/%Y", "%d/%m/%y", "%d %B %Y", "%d %b %Y", "%d-%B-%Y", "%d-%b-%Y", "%d %B%Y", "%Y-%m-%d"]
    for f in fmts:
        try:
            return datetime.datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def iso(d):
    return d.isoformat() if d else None


def clean_desc(desc):
    """Strip account-number style digit runs; collapse person-to-person names (third-party PII)."""
    d = re.sub(r"\s+", " ", desc).strip()
    if re.search(r"osko|payid|fast payment", d, re.I):
        return "Osko / PayID payment"
    d = re.sub(r"\b\d{6,}\b", "", d)
    d = re.sub(r"\*{2,}\d+", "", d)
    return re.sub(r"\s+", " ", d).strip()


def merchant_key(desc):
    d = clean_desc(desc).lower()
    d = re.sub(r"\b(debit card purchase|eftpos debit|withdrawal|deposit|visa purchase|mobile|online)\b", "", d)
    d = re.sub(r"[\d/\.,\-]+", " ", d)
    d = re.sub(r"\b(aus|vic|nsw|qld|wa|sa|tas|act|nt)\b", " ", d)
    return re.sub(r"\s+", " ", d).strip()[:40] or "(blank)"


# ----------------------------------------------------------------------------- categorisation

# order matters: first hit wins.  kind: transfer | debt | spend | income
CATEGORY_RULES = [
    ("Credit card repayment", "transfer", r"payment\s*-?\s*thank|anz.*(cc|credit)|credit card pay|bpay.*(card|visa|anz)"),
    ("Mortgage repayment", "debt", r"mortgage|rocket repa|home loan|loan repay|rocket repay|payment by authority to westpac|westpac bankcorp"),
    ("Internal transfer", "transfer", r"\btfr\b|transfer|trns? to|trn to|offset account|westpac cho|between acc|own acc"),
    ("Tax (ATO)", "spend", r"\bato\b|tax office|australian taxation"),
    ("Groceries", "spend", r"coles|woolworths|aldi|\biga\b|harris farm|costco|supermarket|fruit|butcher"),
    ("Childcare & education", "spend", r"childcare|guardian|kindergarten|school|tuition|early learning|\bela\b"),
    ("Dining, coffee & takeaway", "spend", r"cafe|coffee|restaurant|\bbar\b|\bpub\b|uber\s*eats|doordash|menulog|mccafe|pizza|sushi|kitchen|bakery|sq \*|eatery|bistro"),
    ("Transport & fuel", "spend", r"myki|department of transpor|\buber\b|opal|petrol|\bbp\b|shell|caltex|ampol|7-eleven|linkt|citylink|parking|toll|taxi|train|tram"),
    ("Health", "spend", r"pharmacy|chemist|medical|dental|physio|doctor|clinic|hospital|optom|health"),
    ("Insurance", "spend", r"insurance|nrma|aami|allianz|medibank|bupa|hcf|\bnib\b|metlife|tal life|hannover|zurich|\baia\b"),
    ("Rates, land tax & council", "spend", r"rates|land tax|glen eira|council"),
    ("Utilities & telco", "spend", r"\bagl\b|origin|energy|water|telstra|optus|vodafone|internet|nbn|\bgas\b|electric"),
    ("Centrelink repayments", "spend", r"bpay.*centrelink|centrelink debt"),
    ("Travel", "spend", r"virgin|qantas|jetstar|hotel|airbnb|booking\.com|flight|resort|minor hotels|expedia|travel"),
    ("Subscriptions & digital", "spend", r"netflix|spotify|apple\.com|google|disney|stan\b|youtube|amazon prime|subscription|openai|anthropic|microsoft"),
    ("Shopping & household", "spend", r"amazon|kmart|target|bunnings|jb hi|officeworks|myer|david jones|ikea|big w|the iconic|temu|shop"),
    ("Cash withdrawals", "spend", r"\batm\b|cash out|cash withdrawal"),
    ("Bank fees & interest", "spend", r"annual package fee|account fee|monthly fee|interest charged|\bfee\b"),
    ("Person-to-person payments (review)", "spend", r"osko|payid|fast payment"),
    ("Bills paid by BPAY (review)", "spend", r"bpay"),
]
INCOME_RULES = [
    ("Salary / wages", r"salary|wages|payroll|pay\s*run|employer"),
    ("Rental income", r"real estate|rental|rent\b|property manage"),
    ("Government / Centrelink", r"centrelink|services australia|ato refund|tax refund|family tax"),
    ("Interest & dividends", r"interest|dividend|distribution"),
    ("Business / sole trader receipts", r"invoice|inv\s?\d|reg aus bank|business"),
]


def categorise(desc, is_credit, overrides=None):
    """-> (category, kind). overrides maps merchant_key -> category (agent-curated)."""
    d = desc.lower()
    key = merchant_key(desc)
    if overrides and key in overrides:
        ov = overrides[key]
        kind = {"Internal transfer": "transfer", "Credit card repayment": "transfer", "Mortgage repayment": "debt"}.get(ov)
        return ov, kind or ("income" if is_credit else "spend")
    if is_credit:
        for cat, kind, rx in CATEGORY_RULES:
            if kind in ("transfer", "debt") and re.search(rx, d):
                return cat, "transfer"  # money coming in towards a loan/card is not income
        for cat, rx in INCOME_RULES:
            if re.search(rx, d):
                return cat, "income"
        return "Other deposits (unclassified)", "income"
    for cat, kind, rx in CATEGORY_RULES:
        if re.search(rx, d):
            return cat, kind
    return "Uncategorised", "spend"
