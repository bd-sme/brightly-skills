#!/usr/bin/env python3
"""
Platform library — injects the correct platform x model PDS and TMD reference tables into
the master's {{ModelPDSTable}} / {{ModelTMDTable}} markers. Tables were harvested from the
finalised templates (hyperlinks flattened to plain text) into pdstmd_library.json.
"""
import os, json
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def _q(t): return f"{{{W}}}{t}"

_LIB = None
def _load():
    global _LIB
    if _LIB is None:
        p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pdstmd_library.json")
        try:
            with open(p, encoding="utf-8") as f:
                _LIB = json.load(f)
        except Exception:
            _LIB = {}
    return _LIB

def _key(platform, model):
    p = (platform or "").strip().lower()
    plat = ("Pearl Lite" if ("lite" in p or "saa" in p)
            else "Pearl Plus" if "plus" in p else "Pearl X")
    return f"{plat}|{(model or '').strip()}"

_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_HYPERLINK_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"


def _link_urls(doc, tbl):
    """The library holds every PDS/TMD address as a plain-text run styled as a hyperlink, so it looked like a
    link but could not be clicked (paraplanner, 10 Dec 2026: the DASH Super Simplifier PDS link). Wrap each
    address-only run in a real w:hyperlink pointing at that address, related in this document. Returns the count."""
    n = 0
    for r in list(tbl.iter(_q("r"))):
        if r.getparent() is not None and r.getparent().tag == _q("hyperlink"):
            continue
        url = "".join(t.text or "" for t in r.iter(_q("t"))).strip()
        if not url.startswith(("http://", "https://")) or any(c.isspace() for c in url):
            continue
        h = etree.Element(_q("hyperlink"))
        h.set(f"{{{_R}}}id", doc.part.relate_to(url, _HYPERLINK_RT, is_external=True))
        h.set(_q("history"), "1")
        r.addprevious(h)
        h.append(r)
        n += 1
    return n


def _splice(doc, marker, xml):
    if not xml:
        return 0
    body = doc.element.body
    markers = [el for el in list(body)
               if el.tag == _q("p")
               and marker in "".join(t.text or "" for t in el.iter(_q("t")))]
    if not markers:
        return 0
    for el in markers:
        tbl = etree.fromstring(xml)
        _link_urls(doc, tbl)
        parent = el.getparent(); idx = list(parent).index(el)
        parent.insert(idx + 1, tbl)
        parent.remove(el)
    return len(markers)

NO_TABLE_TEXT = "All PDS and TMD are kept on file as part of the research for this advice."


def _marker_paras(doc, marker):
    return [el for el in list(doc.element.body)
            if el.tag == _q("p") and marker in "".join(t.text or "" for t in el.iter(_q("t")))]


def _no_table_fallback(doc):
    """Model has no PDS/TMD rows in the library (e.g. Conservative, Moderate, Plus High Conviction):
    the PDS marker becomes the owner-approved sentence (17 Dec 2026) and the TMD marker is dropped,
    so the appendix reads as one statement instead of two adviser prompts."""
    n = 0
    for el in _marker_paras(doc, "{{ModelPDSTable}}"):
        runs = list(el.iter(_q("r")))
        for r in runs[1:]:
            r.getparent().remove(r)
        if runs:
            ts = list(runs[0].iter(_q("t")))
            ts[0].text = NO_TABLE_TEXT
            for t in ts[1:]:
                t.getparent().remove(t)
        n += 1
    for el in _marker_paras(doc, "{{ModelTMDTable}}"):
        el.getparent().remove(el)
    return n


def insert_pdstmd(doc, platform, model):
    """Splice the PDS and TMD tables for (platform, model). Returns (pds_n, tmd_n).
    If the combo isn't in the library, writes NO_TABLE_TEXT instead (returns (0, 0))."""
    lib = _load()
    entry = lib.get(_key(platform, model)) or lib.get(_key(platform, (model or "").title()))
    if not entry:
        _no_table_fallback(doc)
        return (0, 0)
    return (_splice(doc, "{{ModelPDSTable}}", entry.get("pds")),
            _splice(doc, "{{ModelTMDTable}}", entry.get("tmd")))
