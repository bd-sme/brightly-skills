#!/usr/bin/env python3
"""
extract_advice_doc.py — prep a Brightday SoA (+ KYC + fact-finder) for QA.

Given the SoA (and optionally the KYC .docx and fact-finder .xlsx), this:
  1. renders the SoA to PDF (LibreOffice) and writes per-page text keyed to the
     document's own footer page numbers,
  2. writes clean markdown for the SoA and the KYC (pandoc),
  3. dumps the spreadsheet's "Insurance Inputs" and "Risk Profile" sheets,
  4. prints an automatic scan: unresolved placeholders, contamination check,
     and a numeric inventory.

Usage:
  python extract_advice_doc.py "SoA.docx" \
      --kyc "KYC.docx" --xlsx "Name.xlsx" --out /tmp/soa \
      --expect Hostplus Marcus --forbid "Prime Super" Naomi

Outputs (with --out /tmp/soa):
  /tmp/soa.pages.txt   page-numbered SoA text
  /tmp/soa.md          clean SoA markdown
  /tmp/soa.kyc.md      clean KYC markdown (if --kyc)
  /tmp/soa.xlsx.txt    key spreadsheet sheets (if --xlsx)

Degrades gracefully if a tool is missing. The LibreOffice call retries with an
isolated user profile if the first attempt fails (fixes the common lock error).
"""
import argparse, os, re, shutil, subprocess, sys, tempfile


def which(*names):
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


# Standard install locations, for machines where LibreOffice isn't on PATH (the usual
# case on a paraplanner's Windows PC, where the skill runs in their own Claude).
_SOFFICE_PATHS = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)


def find_soffice():
    return which("libreoffice", "soffice") or next(
        (p for p in _SOFFICE_PATHS if os.path.exists(p)), None)


def docx_text(src):
    """Plain text of a .docx in body order (paragraphs + table rows), via python-docx.
    The no-LibreOffice / no-pandoc fallback, so the QA always has the document text
    to read rather than silently scanning nothing."""
    try:
        from docx import Document
        from docx.oxml.ns import qn
    except Exception:
        return ""
    try:
        doc = Document(src)
    except Exception:
        return ""
    out = []
    for el in doc.element.body:
        if el.tag == qn("w:p"):
            out.append("".join(t.text or "" for t in el.iter(qn("w:t"))))
        elif el.tag == qn("w:tbl"):
            for tr in el.iter(qn("w:tr")):
                cells = ["".join(t.text or "" for t in tc.iter(qn("w:t"))).strip()
                         for tc in tr.iter(qn("w:tc"))]
                out.append(" | ".join(dict.fromkeys(c for c in cells if c)))
    return "\n".join(out)


def to_pdf(src, workdir):
    if src.lower().endswith(".pdf"):
        return src
    soffice = find_soffice()
    if not soffice:
        return None
    base = [soffice, "--headless", "--convert-to", "pdf", "--outdir", workdir, src]
    cand = os.path.join(workdir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
    from pathlib import Path
    profile = Path(workdir, "loprofile").resolve().as_uri()   # file:///C:/… on Windows
    for extra in ([], ["-env:UserInstallation=" + profile]):
        try:
            subprocess.run(base[:1] + extra + base[1:], check=False,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        except Exception:
            pass
        if os.path.exists(cand):
            return cand
    return None


def pages_from_pdf(pdf):
    try:
        from pypdf import PdfReader
        return [(p.extract_text() or "") for p in PdfReader(pdf).pages]
    except Exception:
        pass
    if which("pdftotext"):
        with tempfile.TemporaryDirectory() as td:
            txt = os.path.join(td, "o.txt")
            subprocess.run(["pdftotext", "-layout", pdf, txt], check=False)
            with open(txt, encoding="utf-8", errors="replace") as f:
                return f.read().split("\x0c")
    return []


def to_markdown(src, out_md):
    if src.lower().endswith(".docx") and not which("pandoc"):
        text = docx_text(src)          # plain-text fallback — still readable by the QA
        if text.strip():
            open(out_md, "w", encoding="utf-8").write(text)
            return True
        return False
    if not which("pandoc") or src.lower().endswith(".pdf"):
        return False
    try:
        subprocess.run(["pandoc", "-t", "markdown", src, "-o", out_md], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        data = open(out_md, encoding="utf-8", errors="replace").read()
        data = re.sub(r"data:image[^)]*", "[IMAGE]", data)
        open(out_md, "w", encoding="utf-8").write(data)
        return True
    except Exception:
        return False


def dump_xlsx(path, out_txt):
    try:
        import warnings, openpyxl
        warnings.filterwarnings("ignore")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        return f"(could not read xlsx: {e})"
    lines = []
    for name in ("Insurance Inputs", "Risk Profile", "Fact Finder"):
        if name not in wb.sheetnames:
            continue
        lines.append(f"=== SHEET: {name} ===")
        ws, n = wb[name], 0
        for row in ws.iter_rows(values_only=True):
            cells = [str(c) for c in row if c is not None and str(c).strip() != ""]
            if cells:
                lines.append(" | ".join(cells)); n += 1
            if n > 120:
                break
    text = "\n".join(lines)
    open(out_txt, "w", encoding="utf-8").write(text)
    return text


PLACEHOLDERS = [
    r"\{\{[^}]+\}\}", r"\[Any/Own\]", r"\[Any\]\s*Occupation",
    r"once you have selected", r"\bTBD\b", r"\bTBC\b", r"\bXXX+\b",
    r"nominate your\s*-", r"\byour\s+-\s", r"\byour\s+_{2,}",
    r"\[[A-Za-z ]{3,30}\]", r"lorem ipsum",
]


def scan(pages, expect, forbid):
    print("\n=== AUTOMATIC SCAN ===")
    if not any(p.strip() for p in pages):
        print("\n   SKIPPED — no SoA text could be extracted, so NOTHING was scanned. "
              "Do not read this as a clean result; check the document by reading it.")
        return
    print("\n[1] Unresolved placeholders / merge fields:")
    hits = []
    for i, pg in enumerate(pages, 1):
        for pat in PLACEHOLDERS:
            for m in re.finditer(pat, pg, flags=re.I):
                hits.append((i, m.group(0).strip()))
    for pgn, txt in hits:
        print(f"   Page {pgn}: {txt!r}")
    if not hits:
        print("   none found (still eyeball headings & the estate/insurance recs)")

    print("\n[2] Contamination check:")
    if forbid:
        found = False
        for term in forbid:
            for i, pg in enumerate(pages, 1):
                if term.lower() in pg.lower():
                    print(f"   FORBIDDEN {term!r} on Page {i}"); found = True
        if not found:
            print("   no forbidden terms found")
    if expect:
        full = "\n".join(pages).lower()
        for term in expect:
            print(f"   expected {term!r}: {'ok' if term.lower() in full else 'MISSING'}")
    if not forbid and not expect:
        print("   (pass --expect / --forbid with KYC names & fund to enable)")

    print("\n[3] Money figures (reconcile vs KYC target sums & across sections):")
    money = {}
    for i, pg in enumerate(pages, 1):
        for m in re.finditer(r"\$[\d,]+(?:\.\d{2})?", pg):
            money.setdefault(m.group(0), set()).add(i)
    for val in sorted(money, key=lambda v: float(v.replace("$", "").replace(",", "") or 0)):
        print(f"   {val:>15}  pages {','.join(str(p) for p in sorted(money[val]))}")

    print("\n[4] Waiting/benefit periods & %s:")
    per = {}
    for i, pg in enumerate(pages, 1):
        for m in re.finditer(r"(\d+\s*(?:day|year)s?\b|to age \d+|\d{1,3}(?:\.\d+)?%)", pg, flags=re.I):
            per.setdefault(m.group(0).lower(), set()).add(i)
    for k in sorted(per):
        print(f"   {k:>12}  pages {','.join(str(p) for p in sorted(per[k]))}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("soa")
    ap.add_argument("--kyc")
    ap.add_argument("--xlsx")
    ap.add_argument("--out", required=True,
                    help="output path PREFIX for this run — must be unique per client/run "
                         "(e.g. a per-run scratch dir). No default: a shared prefix would let "
                         "two concurrent QA runs silently overwrite each other's extracted SoA/"
                         "KYC/spreadsheet text and assemble a report from mixed clients.")
    ap.add_argument("--expect", nargs="*", default=[])
    ap.add_argument("--forbid", nargs="*", default=[])
    args = ap.parse_args()

    if not os.path.exists(args.soa):
        sys.exit(f"file not found: {args.soa}")
    workdir = tempfile.mkdtemp()

    pdf = to_pdf(args.soa, workdir)
    pages = pages_from_pdf(pdf) if pdf else []
    if pages:
        with open(args.out + ".pages.txt", "w", encoding="utf-8") as f:
            for i, pg in enumerate(pages, 1):
                f.write(f"\n===== PAGE {i} =====\n{pg}\n")
        print(f"wrote {args.out}.pages.txt ({len(pages)} pages)")
    else:
        text = docx_text(args.soa) if args.soa.lower().endswith(".docx") else ""
        if text.strip():
            # No PDF renderer: one "page" of the whole document, so the scan still runs.
            # Page numbers in findings are then unavailable — cite the section heading.
            pages = [text]
            with open(args.out + ".pages.txt", "w", encoding="utf-8") as f:
                f.write("\n===== WHOLE DOCUMENT (no page numbers — LibreOffice not found) =====\n")
                f.write(text + "\n")
            print(f"wrote {args.out}.pages.txt (whole document, no page numbers — "
                  "LibreOffice not found; cite section headings instead of pages)")
        else:
            print("WARNING: no SoA text could be extracted (no LibreOffice/pypdf/pdftotext, "
                  "and python-docx failed). The automatic scan is SKIPPED.")

    if to_markdown(args.soa, args.out + ".md"):
        print(f"wrote {args.out}.md")
    if args.kyc and os.path.exists(args.kyc) and to_markdown(args.kyc, args.out + ".kyc.md"):
        print(f"wrote {args.out}.kyc.md  <-- READ THIS FIRST (source of truth)")
    if args.xlsx and os.path.exists(args.xlsx):
        dump_xlsx(args.xlsx, args.out + ".xlsx.txt")
        print(f"wrote {args.out}.xlsx.txt  (Insurance Inputs / Risk Profile)")

    scan(pages, args.expect, args.forbid)


if __name__ == "__main__":
    main()
