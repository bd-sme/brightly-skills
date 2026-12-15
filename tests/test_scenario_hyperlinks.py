"""Hyperlinks copied in from scenario_library.docx keep their target (2 Dec 2026).

The relationship map was always empty (etree was not imported where it was used), so the Omnium research
link in every insurance SOA lost its target and Word showed 'Error! Hyperlink reference not valid'."""
import copy
import io
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "newsoatool"))
import soatool  # noqa: E402


def test_rel_map_loads_library_hyperlinks():
    targets = {t for (_, t, ext) in soatool.SCENARIO_REL_MAP.values() if ext}
    assert "https://www.omnium.com.au/" in targets


def test_injected_hyperlink_keeps_its_target():
    doc = Document(str(ROOT / "newsoatool" / "Master_SOA_Template.docx"))
    blocks = [e for els in soatool.DEFAULT_SCENARIO_LIBRARY.values() for e in els
              if any(n.tag == qn("w:hyperlink") for n in e.iter())]
    assert blocks, "expected the library's Omnium paragraphs to hold hyperlinks"
    for block in blocks:
        new = copy.deepcopy(block)
        soatool._remap_injected_rels(new, doc)
        for h in (n for n in new.iter() if n.tag == qn("w:hyperlink")):
            rid = h.get(qn("r:id"))
            assert rid, "hyperlink lost its relationship"
            rel = doc.part.rels[rid]
            assert rel.is_external and rel.target_ref.startswith("https://")
    # and the saved file keeps them
    buf = io.BytesIO()
    doc.save(buf)
    assert b"omnium.com.au" in __import__("zipfile").ZipFile(buf).read("word/_rels/document.xml.rels")
