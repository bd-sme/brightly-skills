#!/opt/homebrew/bin/python3
"""
read_scope.py -- parse the saved "Scoping notes" PDF from the Scope Price Check tool
(https://gbxcaillin.github.io/scope/) into scope.json.

Usage:
  read_scope.py --pdf "<.../Scope/Scoping notes - X - 2026-10-16.pdf>"
  read_scope.py --client-folder "<client folder>"      # finds the newest Scope/*.pdf

Prints scope JSON on stdout. Exit 0 ok; 2 if no scope PDF / modules could not be read.

What it reads: client name, meeting date, modules in scope, the package/individual
comparison (for context only), the meeting 1 notes (Q&A text), and each section's
"Documents to request" checkbox lines. The tool's rule: if nothing is ticked in a
section, every document for that module is requested; if any are ticked, only those.
"""
import argparse
import glob
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cdr_lib import extract_pdf  # noqa: E402

MODULES = ["Super and insurance", "Cash flow and budgeting", "Mortgage and debt", "Investment property",
           "Investments outside super", "Tax planning", "Education funding", "Wider estate planning"]
SECTIONS = ["About the client"] + MODULES[1:] + ["General notes"]


def split_partners(client):
    """'Pat and Sam Example' -> ['Pat Example', 'Sam Example']: a first name on its
    own shares the surname that follows it."""
    names = [n.strip() for n in re.split(r"\s+and\s+|\s*&\s*", client) if n.strip()]
    surname = next((n.split()[-1] for n in reversed(names) if len(n.split()) > 1), None)
    return [n if len(n.split()) > 1 or not surname else "%s %s" % (n, surname) for n in names]


def find_scope_pdf(client_folder):
    pats = [os.path.join(client_folder, "Scope", "*.pdf"), os.path.join(client_folder, "**", "Scoping notes*.pdf")]
    hits = []
    for p in pats:
        hits += glob.glob(p, recursive=True)
    hits = sorted(set(hits), key=os.path.getmtime, reverse=True)
    return hits[0] if hits else None


def _follow_items(block):
    """'Cover in the follow-up call' items. Each starts with '- ' in the PDF. A long item wraps onto the
    next line without the dash, and that continuation starts mid-sentence (lower case). Any other line
    ends the list: in the last section, the fee notes and the document-request email follow it."""
    items = []
    for line in block.split("\n"):
        s = line.strip()
        if not s:
            continue
        if s.startswith("- "):
            items.append(s[2:].strip())
        elif items and s[0].islower():
            items[-1] += " " + s
        else:
            break
    return items


def parse_scope(pdf):
    ex = extract_pdf(pdf)
    if not ex["pages"]:
        raise ValueError("could not read scope PDF: %s" % ", ".join(ex["flags"]))
    text = "\n".join(ex["pages"])
    text = re.sub(r"^.*scoping notes\s+Page \d+ of \d+\s*$", "", text, flags=re.M)
    out = {"source_pdf": os.path.basename(pdf), "flags": []}
    m = re.search(r"Client:\s*(.+)", text)
    out["client"] = m.group(1).strip() if m else None
    m = re.search(r"Meeting date:\s*(\d{4}-\d{2}-\d{2})", text)
    out["meeting_date"] = m.group(1) if m else None
    m = re.search(r"Super balance used for pricing:\s*\$([\d,]+)", text)
    out["super_balance_for_pricing"] = int(m.group(1).replace(",", "")) if m else None
    m = re.search(r"\nScope\s*\n(.*?)\nFee comparison", text, re.S)
    mods = []
    if m:
        for line in m.group(1).split("\n"):
            name = line.strip().lstrip("-").strip()
            if name:
                mods.append(name)
    out["modules"] = mods
    unknown = [x for x in mods if x not in MODULES]
    if unknown:
        out["flags"].append("Unrecognised scope line(s): %s" % unknown)
    if not mods:
        out["flags"].append("No scope modules found")
    # fee headline (context only)
    m = re.search(r"((?:Holistic|Family Foundations|Home and Family)[^\n]*saves[^\n]*)", text)
    out["fee_headline"] = m.group(1).strip() if m else None
    # Meeting notes: split on section headings, collect Q&A and document checkboxes
    mn = text.split("Meeting 1 notes", 1)
    notes = {}
    if len(mn) == 2:
        body = mn[1]
        idx = []
        for s in SECTIONS:
            mm = re.search(r"^%s\s*$" % re.escape(s), body, re.M)
            if mm:
                idx.append((mm.start(), s))
        idx.sort()
        for i, (pos, s) in enumerate(idx):
            end = idx[i + 1][0] if i + 1 < len(idx) else len(body)
            sec = body[pos:end]
            docs = re.findall(r"^\s*\[([ xX✓✔])\]\s*(.+)$", sec, re.M)
            qa = re.split(r"Documents to request|Cover in the follow-up call", sec)[0]
            qa = qa.split("\n", 1)[1].strip() if "\n" in qa else ""
            follow = re.search(r"Cover in the follow-up call\s*\n(.*?)(?:\nOther notes|\Z)", sec, re.S)
            notes[s] = {
                "notes_text": re.sub(r"\n{2,}", "\n", qa),
                "document_lines": [{"text": d[1].strip(), "ticked": d[0] in "xX✓✔"} for d in docs],
                "follow_up_call": _follow_items(follow.group(1)) if follow else [],
            }
    out["sections"] = notes
    # who is who: 'Partner 1 ... (Full Name)'
    parts = re.findall(r"Partner (\d):[^\n]*\n([^\n]+)", text)
    out["partners_stated"] = [{"slot": a, "answer": b.strip()} for a, b in parts]
    if out["client"]:
        out["partners"] = split_partners(out["client"])
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf")
    ap.add_argument("--client-folder")
    ap.add_argument("--out")
    a = ap.parse_args()
    pdf = a.pdf or (find_scope_pdf(a.client_folder) if a.client_folder else None)
    if not pdf or not os.path.exists(pdf):
        print(json.dumps({"error": "no scope PDF found", "hint": "Save the Scope Price Check page as PDF into the client's Scope folder"}))
        return 2
    try:
        res = parse_scope(pdf)
    except ValueError as e:
        print(json.dumps({"error": str(e)}))
        return 2
    s = json.dumps(res, indent=2, ensure_ascii=False)
    if a.out:
        with open(a.out, "w", encoding="utf-8") as f:
            f.write(s)
    print(s)
    return 0 if res["modules"] else 2


if __name__ == "__main__":
    sys.exit(main())
