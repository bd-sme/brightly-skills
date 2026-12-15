#!/usr/bin/env python3
"""
extract_client_docs.py -- convert one client's source documents to a single
labelled text bundle so the agent can read them and fill a tracker row.

Reads the best candidate per category from a manifest produced by
discover_clients.py (or classifies a folder on the fly). Handles:
  .docx  -> python-docx (paragraphs + tables)   [no LibreOffice needed]
  .pdf   -> pdfplumber, else pdftotext, else pypdf
  .xlsx  -> openpyxl (non-empty cells per sheet)
  .doc   -> LibreOffice if available, else a note (legacy Word)

Usage:
  python extract_client_docs.py --manifest /tmp/manifest.json --client "Client One" \
      --out /tmp/alex.bundle.txt
  python extract_client_docs.py --folder "<.../Current Clients/Client One>" \
      --out /tmp/alex.bundle.txt

The bundle is grouped by document type in the order the agent should read them:
KYC (scope/adviser) -> Fact Find (existing position) -> SOA (recommendations) ->
OFA/App form/Insurance/Consent (fees + implementation). Read the field guide
(references/field-guide.md) alongside it to know which column each value feeds.
"""
import argparse, json, os, re, shutil, subprocess, sys, tempfile

READ_ORDER = ["kyc", "fact_find", "soa_draft", "soa_signed", "ofa",
              "app_form", "insurance", "consent"]
LABELS = {
    "kyc": "KYC FILE NOTE (scope, advice type, adviser, risk profile)",
    "fact_find": "FACT FIND (age, existing super & insurance, adviser)",
    "soa_draft": "STATEMENT OF ADVICE - DRAFT (recommendations, fees)",
    "soa_signed": "STATEMENT OF ADVICE - SIGNED (recommendations, ATP/dates)",
    "ofa": "ONGOING FEE ARRANGEMENT (OFA fee, commencement/renewal, consent)",
    "app_form": "APPLICATION FORM (new account number, application status)",
    "insurance": "INSURANCE (needs analysis / summary / pre-assessment / quote)",
    "consent": "FEE CONSENT (product & licensee fee consent)",
}


def which(*names):
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


def read_docx(path):
    try:
        import docx
    except Exception:
        return None
    try:
        d = docx.Document(path)
    except Exception as e:
        return f"(could not open docx: {e})"
    out = []
    for p in d.paragraphs:
        t = p.text.strip()
        if t:
            out.append(t)
    for ti, tbl in enumerate(d.tables, 1):
        out.append(f"\n[TABLE {ti}]")
        for row in tbl.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                out.append(" | ".join(cells))
    return "\n".join(out)


def read_pdf(path):
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            return "\n".join((pg.extract_text() or "") for pg in pdf.pages)
    except Exception:
        pass
    if which("pdftotext"):
        with tempfile.TemporaryDirectory() as td:
            o = os.path.join(td, "o.txt")
            subprocess.run(["pdftotext", "-layout", path, o], check=False)
            try:
                return open(o, encoding="utf-8", errors="replace").read()
            except OSError:
                pass
    try:
        from pypdf import PdfReader
        return "\n".join((p.extract_text() or "") for p in PdfReader(path).pages)
    except Exception as e:
        return f"(could not read pdf: {e})"


def read_xlsx(path):
    try:
        import warnings, openpyxl
        warnings.filterwarnings("ignore")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        return f"(could not read xlsx: {e})"
    lines = []
    for name in wb.sheetnames:
        rows, n = [], 0
        for row in wb[name].iter_rows(values_only=True):
            cells = [str(c) for c in row if c is not None and str(c).strip() != ""]
            if cells:
                rows.append(" | ".join(cells)); n += 1
            if n > 200:
                rows.append("... (sheet truncated at 200 rows)"); break
        if rows:
            lines.append(f"--- sheet: {name} ---")
            lines.extend(rows)
    return "\n".join(lines)


def read_doc(path):
    soffice = which("libreoffice", "soffice")
    if not soffice:
        return "(legacy .doc - LibreOffice not installed; convert manually or open the .pdf/.docx equivalent)"
    with tempfile.TemporaryDirectory() as td:
        subprocess.run([soffice, "--headless", "--convert-to", "txt:Text",
                        "--outdir", td, path], check=False,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
        cand = os.path.join(td, os.path.splitext(os.path.basename(path))[0] + ".txt")
        if os.path.exists(cand):
            return open(cand, encoding="utf-8", errors="replace").read()
    return "(could not convert legacy .doc)"


def read_any(path):
    ext = os.path.splitext(path.lower())[1]
    if ext == ".docx":
        return read_docx(path) or "(python-docx not installed)"
    if ext == ".pdf":
        return read_pdf(path)
    if ext in (".xlsx", ".xlsm"):
        return read_xlsx(path)
    if ext in (".doc", ".xls"):
        return read_doc(path) if ext == ".doc" else read_xlsx(path)
    return f"(unsupported file type: {ext})"


def get_docs(args):
    if args.manifest:
        m = json.load(open(args.manifest, encoding="utf-8"))
        for c in m["clients"]:
            if args.client and args.client.lower() in c["name"].lower():
                return c["name"], c["docs"]
        sys.exit(f"client {args.client!r} not found in manifest")
    if args.folder:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from discover_clients import classify_client
        return os.path.basename(args.folder.rstrip("/\\")), classify_client(args.folder)
    sys.exit("provide --manifest (+ --client) or --folder")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--manifest")
    ap.add_argument("--client")
    ap.add_argument("--folder")
    ap.add_argument("--out")
    ap.add_argument("--cap", type=int, default=60000, help="max chars per document")
    ap.add_argument("--types", nargs="*", default=READ_ORDER,
                    help="which doc categories to include")
    args = ap.parse_args()

    name, docs = get_docs(args)
    parts = [f"CLIENT: {name}", "=" * 70]
    for cat in READ_ORDER:
        if cat not in args.types or not docs.get(cat):
            continue
        path = docs[cat][0]  # best candidate
        parts.append(f"\n\n########## {LABELS.get(cat, cat.upper())} ##########")
        parts.append(f"# source: {os.path.basename(path)}")
        text = read_any(path) or ""
        if len(text) > args.cap:
            text = text[:args.cap] + f"\n... (truncated at {args.cap} chars)"
        parts.append(text)
        if len(docs[cat]) > 1:
            alts = ", ".join(os.path.basename(p) for p in docs[cat][1:4])
            parts.append(f"\n# other {cat} candidates not shown: {alts}")

    missing = [c for c in args.types if not docs.get(c)]
    if missing:
        parts.append(f"\n\n########## MISSING DOCUMENT TYPES ##########\n{', '.join(missing)}"
                     "\n(fields sourced only from these -> mark 'TBC' in the row)")

    bundle = "\n".join(parts)
    if args.out:
        open(args.out, "w", encoding="utf-8").write(bundle)
        print(f"wrote {args.out} ({len(bundle):,} chars) for {name}")
    else:
        print(bundle)


if __name__ == "__main__":
    main()
