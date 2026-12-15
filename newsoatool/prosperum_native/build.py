#!/usr/bin/env python3
"""Build the Prosperum native templates (templates/*.docx) from wording/*.json.

A builder script: run it after editing any wording file, then commit the regenerated .docx with the JSON
(tests/test_prosperum_native.py fails if they drift). Styles and page set-up come from the Prosperum master
(practices/prosperum/Master_SOA_Template.docx), so these documents match the Prosperum SOA. The agent never runs it.

Wording-file blocks (an ordered list under "blocks"):
  {"t": "title"|"h1"|"h2"|"h3"|"p"|"small", "text": "...", "bold": bool, "align": "center"|"right", "keep": bool}
  {"t": "bullets", "items": ["...", ...]}
  {"t": "lines", "text": "{{AddresseeBlock}}"}          multi-line value (the filler splits on newlines)
  {"t": "slot", "name": "PortfolioValuation"}           replaced by a computed table/paragraphs (see fill.py SLOTS)
  {"t": "if", "when": "Key", "blocks": [...]}           kept only when switch Key is true
  {"t": "unless", "when": "Key", "blocks": [...]}       kept only when switch Key is false
  {"t": "break"}                                        page break
Codes are {{Name}}; anything not supplied stays visible and is reported by fill.py, never silently blank.

Usage: python3 newsoatool/prosperum_native/build.py [name ...]
"""
import glob
import json
import os
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
MASTER = os.path.join(HERE, "..", "practices", "prosperum", "Master_SOA_Template.docx")
WORDING = os.path.join(HERE, "wording")
OUT = os.path.join(HERE, "templates")
ALIGN = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}
STYLE = {"title": "Title", "h1": "Heading 1", "h2": "Heading 2", "h3": "Heading 3", "p": "Normal", "small": "Normal"}


def clear_body(doc):
    body = doc.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)
    sect = body.find(qn("w:sectPr"))
    for ref in list(sect):
        if ref.tag in (qn("w:headerReference"), qn("w:footerReference"), qn("w:titlePg")):
            sect.remove(ref)


def drop_unused_media(doc):
    xml = doc.element.xml
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype.endswith("/image") and ('"%s"' % rid) not in xml:
            doc.part.rels.pop(rid)


def render(doc, blocks):
    def para(text, style="Normal", bold=False, align=None, size=None, keep=False):
        p = doc.add_paragraph(style=style)
        if text:
            r = p.add_run(text)            # one run per paragraph, so a {{Code}} is never split across runs
            r.bold = bold or None
            if size:
                r.font.size = Pt(size)
        if align:
            p.alignment = ALIGN[align]
        p.paragraph_format.space_after = Pt(6)
        if keep:
            p.paragraph_format.keep_with_next = True
        return p

    for b in blocks:
        t = b["t"]
        if t in STYLE:
            para(b.get("text", ""), STYLE[t], b.get("bold", False), b.get("align"), 8 if t == "small" else None,
                 b.get("keep", t in ("h1", "h2", "h3")))
        elif t == "bullets":
            for it in b["items"]:
                para(it, "List Bullet")
        elif t == "lines":
            para(b["text"])
        elif t == "slot":
            para("{{Slot_%s}}" % b["name"])
        elif t in ("if", "unless"):
            tag = ("DeleteIfNot_" if t == "if" else "DeleteIf_") + b["when"]
            para("{{%s}}" % tag)
            render(doc, b["blocks"])
            para("{{End%s}}" % tag)
        elif t == "break":
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        elif t == "group":                     # a named, reusable run of blocks
            render(doc, b["blocks"])
        elif t == "use":                       # shared wording: render another file's group (one source, no drift)
            render(doc, find_group(b["from"], b["id"]))
        else:
            raise ValueError(f"unknown block type {t!r}")


def find_group(name, gid):
    spec = json.load(open(os.path.join(WORDING, name + ".json"), encoding="utf-8"))
    def walk(blocks):
        for b in blocks:
            if b["t"] == "group" and b["id"] == gid:
                return b["blocks"]
            found = walk(b.get("blocks", [])) if b["t"] in ("group", "if", "unless") else None
            if found is not None:
                return found
        return None
    found = walk(spec["blocks"])
    if found is None:
        raise ValueError(f"no group {gid!r} in wording/{name}.json")
    return found


def build(name):
    spec = json.load(open(os.path.join(WORDING, name + ".json"), encoding="utf-8"))
    doc = Document(MASTER)
    clear_body(doc)
    render(doc, spec["blocks"])
    drop_unused_media(doc)
    cp = doc.core_properties
    cp.title, cp.subject, cp.author = spec["title"], f"Prosperum native template ({name})", "Brightly"
    cp.comments = f"Generated by prosperum_native/build.py from wording/{name}.json v{spec['version']}"
    os.makedirs(OUT, exist_ok=True)
    out = os.path.join(OUT, name + ".docx")
    doc.save(out)
    return out


def main(names):
    names = names or sorted(os.path.splitext(os.path.basename(p))[0] for p in glob.glob(os.path.join(WORDING, "*.json")))
    for n in names:
        print("built", os.path.relpath(build(n), os.path.join(HERE, "..", "..")))


if __name__ == "__main__":
    main(sys.argv[1:])
