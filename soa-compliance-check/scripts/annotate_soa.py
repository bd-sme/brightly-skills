#!/usr/bin/env python3
"""
annotate_soa.py — produce a "Draft Checked" marked-up copy of a Brightday SoA.

Takes the ORIGINAL SoA Draft (.docx) plus a JSON list of QA findings and writes
a NEW annotated copy into the client's Brightly folder. For each finding it
highlights the offending paragraph and inserts a colour-coded "Brightly QA"
review note immediately before it, so the paraplanner can see exactly what to
change and why. Consistent with soatool's "⚑ Brightly Review" annotation style.

It NEVER modifies the original draft (refuses if --out resolves to the input)
and NEVER produces a FINAL SoA — a human paraplanner/adviser applies the edits
and saves the FINAL themselves.

Findings JSON — a list of objects:
  [
    {
      "search_text": "verbatim phrase from the SoA paragraph to anchor to",
      "tier":  "Critical" | "Material" | "Minor",
      "label": "safe to apply" | "confirm value" | "reword" |
               "adviser decision" | "confirm with client",
      "page":  "17",                     # optional, the document footer page
      "issue": "what is wrong",          # short
      "fix":   "the suggested correction"
    }
  ]

Usage:
  python3 annotate_soa.py "SOA_Draft_<Client>_YYYYMMDD.docx" \
      --findings findings.json \
      --out "/.../<Client>/Brightly/SOA_Draft_Checked_<Client>_YYYYMMDD.docx" \
      --client "Emery Ellery"

Output: the annotated .docx at --out, plus a printed summary of how many
findings were anchored and which could not be matched (include those in the
findings report so nothing is lost).
"""
import argparse, io, json, os, sys

# House font: every Word/Excel output is Calibri (shared/house_font.py).
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "shared"))
from house_font import calibri_file  # noqa: E402


def _fail(msg):
    print(f"ERROR: {msg}", file=sys.stderr)
    sys.exit(1)


# Highlight colour + note colour per severity tier.
TIER_STYLE = {
    "critical": ("RED",          "C00000"),   # highlight, note-text hex
    "material": ("YELLOW",       "C05000"),
    "minor":    ("BRIGHT_GREEN", "3C6E00"),
}


def _note_element(text, hex_colour):
    """Build a bold-italic 8pt Calibri coloured review-note paragraph element."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "40")
    pPr.append(spacing)
    p.append(pPr)

    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rPr.append(OxmlElement("w:b"))
    rPr.append(OxmlElement("w:i"))
    for tag in ("w:sz", "w:szCs"):
        el = OxmlElement(tag)
        el.set(qn("w:val"), "16")  # 8pt
        rPr.append(el)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), hex_colour)
    rPr.append(col)
    fnt = OxmlElement("w:rFonts")
    fnt.set(qn("w:ascii"), "Calibri")
    fnt.set(qn("w:hAnsi"), "Calibri")
    rPr.append(fnt)
    r.append(rPr)

    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    p.append(r)
    return p


def _banner(doc, client, applied, unmatched):
    """Insert a 'DRAFT CHECKED' banner as the first paragraph of the body."""
    line = (f"⚑ DRAFT CHECKED — Brightly SoA QA"
            f"{' for ' + client if client else ''}. "
            f"{applied} annotation(s) inserted"
            f"{f', {unmatched} finding(s) in the report only' if unmatched else ''}. "
            f"This is NOT a final SoA — review each note, apply the edits, then "
            f"save your FINAL SoA separately. The original draft is unchanged.")
    el = _note_element(line, "C00000")
    body = doc.paragraphs[0]._element if doc.paragraphs else None
    if body is not None:
        body.addprevious(el)
    else:
        doc._body._element.insert(0, el)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("soa", help="path to the ORIGINAL SoA Draft .docx")
    ap.add_argument("--findings", required=True, help="path to findings JSON")
    ap.add_argument("--out", required=True, help="output path (in the Brightly folder)")
    ap.add_argument("--client", default="", help="client name for the banner")
    args = ap.parse_args()

    if not os.path.exists(args.soa):
        _fail(f"SoA not found: {args.soa!r}")
    if not os.path.exists(args.findings):
        _fail(f"findings JSON not found: {args.findings!r}")
    if os.path.abspath(args.out) == os.path.abspath(args.soa):
        _fail("--out must not be the original draft; the original is left untouched")
    if not args.out.lower().endswith(".docx"):
        _fail("--out must be a .docx path")
    if "final" in os.path.basename(args.out).lower():
        _fail("this tool never writes a FINAL SoA — name the output 'Draft Checked'")

    try:
        from docx import Document
        from docx.enum.text import WD_COLOR_INDEX
    except ImportError:
        _fail("python-docx is required — run: pip3 install python-docx")

    with open(args.findings, encoding="utf-8") as f:
        findings = json.load(f)
    if not isinstance(findings, list):
        _fail("findings JSON must be a list of finding objects")

    doc = Document(args.soa)
    paras = doc.paragraphs
    annotated = set()
    applied, unmatched = 0, []

    for fnd in findings:
        search = (fnd.get("search_text") or "").strip()
        if not search:
            unmatched.append(fnd); continue
        tier = (fnd.get("tier") or "material").strip().lower()
        hl_name, hex_colour = TIER_STYLE.get(tier, TIER_STYLE["material"])

        idx = None
        for i, p in enumerate(paras):
            if search.lower() in p.text.lower() and i not in annotated:
                idx = i; break
        if idx is None:
            unmatched.append(fnd); continue
        annotated.add(idx)
        para = paras[idx]

        for run in para.runs:
            run.font.highlight_color = getattr(WD_COLOR_INDEX, hl_name)

        label = (fnd.get("label") or "").strip()
        page = (str(fnd.get("page")).strip() if fnd.get("page") else "")
        issue = (fnd.get("issue") or "").strip()
        fix = (fnd.get("fix") or "").strip()
        head = f"⚑ Brightly QA [{tier.capitalize()}]"
        if label:
            head += f" ({label})"
        if page:
            head += f" p.{page}"
        note = f"{head} — {issue}"
        if fix:
            note += f"   →  Fix: {fix}"
        para._element.addprevious(_note_element(note, hex_colour))
        applied += 1

    _banner(doc, args.client, applied, len(unmatched))

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    doc.save(args.out)
    calibri_file(args.out)
    print(f"wrote {args.out}")
    print(f"  anchored {applied} finding(s); {len(unmatched)} unmatched")
    for fnd in unmatched:
        q = (fnd.get("search_text") or "(no search_text)")[:60]
        print(f"  UNMATCHED (report only): {fnd.get('tier','?')} — {q!r}")


if __name__ == "__main__":
    main()
