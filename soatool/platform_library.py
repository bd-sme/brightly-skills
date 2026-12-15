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
        parent = el.getparent(); idx = list(parent).index(el)
        parent.insert(idx + 1, tbl)
        parent.remove(el)
    return len(markers)

def insert_pdstmd(doc, platform, model):
    """Splice the PDS and TMD tables for (platform, model). Returns (pds_n, tmd_n).
    Leaves markers in place if the combo isn't in the library."""
    lib = _load()
    entry = lib.get(_key(platform, model)) or lib.get(_key(platform, (model or "").title()))
    if not entry:
        return (0, 0)
    return (_splice(doc, "{{ModelPDSTable}}", entry.get("pds")),
            _splice(doc, "{{ModelTMDTable}}", entry.get("tmd")))
