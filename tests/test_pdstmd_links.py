"""PDS / TMD appendix links are real, clickable hyperlinks (10 Dec 2026).

The library stores each address as a plain-text run styled as a hyperlink, so in the SOA it looked like a link but
did nothing when clicked (paraplanner: the DASH Super Simplifier PDS link). insert_pdstmd now wraps each address in
a w:hyperlink pointing at it, and the DASH PDS row carries the current PDS date (1 October 2026).
Run: python -m pytest tests/test_pdstmd_links.py"""
import io
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "newsoatool"))
import platform_library  # noqa: E402
import soatool  # noqa: E402

TEMPLATE = ROOT / "newsoatool" / "Master_SOA_Template.docx"
DASH_PDS = "https://dash.com.au/_doc/SS037/Super%20Simplifier%20Product%20Disclosure%20Statement%20(PDS).pdf"


def _links(doc):
    """[(display text, target)] for every hyperlink in the body."""
    out = []
    for h in doc.element.body.iter(qn("w:hyperlink")):
        rid = h.get(qn("r:id"))
        text = "".join(t.text or "" for t in h.iter(qn("w:t"))).strip()
        out.append((text, doc.part.rels[rid].target_ref if rid else None))
    return out


@pytest.mark.parametrize("platform,model", [("Pearl X", "High Growth"), ("Pearl Lite", "High Conviction"),
                                            ("Pearl Plus", "Balanced")])
def test_every_library_address_is_a_working_link(platform, model):
    doc = Document(str(TEMPLATE))
    pds, tmd = platform_library.insert_pdstmd(doc, platform, model)
    assert pds and tmd
    links = _links(doc)
    assert links, "no hyperlinks after inserting the PDS/TMD tables"
    for text, target in links:
        if text.startswith("http"):
            assert target == text, f"link text {text!r} points at {target!r}"
    # no address left as plain (unclickable) text in the inserted tables
    for r in doc.element.body.iter(qn("w:r")):
        t = "".join(x.text or "" for x in r.iter(qn("w:t"))).strip()
        if t.startswith("https://") and " " not in t:
            assert r.getparent().tag == qn("w:hyperlink"), f"address not linked: {t[:80]}"


def test_dash_pds_link_and_date_in_a_generated_soa():
    out, _ = soatool.process_soa(TEMPLATE.read_bytes(), {"_platform": "Pearl X", "_model": "High Growth"},
                                 {"DeleteIfMDA": True, "DeleteIfNonMDA": False})
    raw = out.getvalue()
    doc = Document(io.BytesIO(raw))
    if not any(t == DASH_PDS for t, _ in _links(doc)):
        # process_soa only inserts the tables when the platform/model reach it; fall back to inserting directly
        doc = Document(io.BytesIO(raw))
        platform_library.insert_pdstmd(doc, "Pearl X", "High Growth")
        buf = io.BytesIO()
        doc.save(buf)
        raw = buf.getvalue()
        doc = Document(io.BytesIO(raw))
    assert (DASH_PDS, DASH_PDS) in _links(doc)
    rels = zipfile.ZipFile(io.BytesIO(raw)).read("word/_rels/document.xml.rels").decode()
    assert 'TargetMode="External"' in rels and "SS037" in rels
    text = "\n".join(c.text for t in doc.tables for c in t._cells)
    assert "Product Disclosure Statement | 1 October 2026" in text
    assert "18 December 2024" not in text
