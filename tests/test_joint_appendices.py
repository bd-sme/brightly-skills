"""Appendix numbering in single and joint SOAs (2 Dec 2026).

1. Single SOA: when the MDA appendix is removed (Pearl Lite), the body's references ('stated in Appendix 5',
   'Appendix 6 of this document') move with the renumbered headings.
2. Joint SOA (Pearl Lite partner + MDA partner): appendices are matched by title, not number, so each appears once,
   numbered 1..n; identical appendices are shown once, unlabelled; each partner's references point at the right
   joint appendix; the per-person name labels are flush left.
Run: python -m pytest tests/test_joint_appendices.py"""
import io
import re
import sys
import tempfile
from pathlib import Path

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "newsoatool"))
import appendix_numbers as AN  # noqa: E402
import joint_soa  # noqa: E402
import soatool  # noqa: E402

TEMPLATE = ROOT / "newsoatool" / "Master_SOA_Template.docx"
LITE = {"DeleteIfMDA": False, "DeleteIfNonMDA": True}
MDA = {"DeleteIfMDA": True, "DeleteIfNonMDA": False}
REFS = {  # sentence fragment -> the appendix title it must point at
    "assumptions of the fee comparison table are stated in": "Platform Fee Comparison Assumptions",
    "target market determinations can be found in": "Product Disclosure Statements",
}


def _build(conditionals):
    out, _ = soatool.process_soa(TEMPLATE.read_bytes(), {}, dict(conditionals))
    return out.getvalue()


@pytest.fixture(scope="module")
def drafts():
    return {"lite": _build(LITE), "mda": _build(MDA)}


def _headings(doc):
    """{number: title} of the body appendix headings."""
    out, started = {}, False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "Executive Summary":
            started = True
        if started and p.style.name.startswith("Heading 1"):
            m = AN.HEAD_RE.match(t)
            if m:
                assert int(m.group(1)) not in out, f"two headings numbered {m.group(1)}"
                out[int(m.group(1))] = t
    return out


def _check_refs(doc):
    heads = _headings(doc)
    found = 0
    for p in doc.paragraphs:
        for frag, title in REFS.items():
            if frag in p.text:
                n = int(re.search(frag + r"\s+Appendix\s+(\d+)", p.text).group(1))
                assert title in heads.get(n, ""), f"'{frag} Appendix {n}' but Appendix {n} is {heads.get(n)!r}"
                found += 1
    return found


# ------------------------------------------------------------------------------------------------ helpers
def test_rewrite_refs_keeps_runs():
    p = OxmlElement("w:p")
    for txt in ("See Appen", "dix 5 and Appendix ", "6", " here."):
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = txt
        r.append(t)
        p.append(r)
    assert AN.rewrite_refs(p, {5: 4, 6: 5}) == 2
    assert AN.ptext(p) == "See Appendix 4 and Appendix 5 here."
    assert len(p.findall(qn("w:r"))) == 4


def test_strip_number():
    assert AN.strip_number("Appendix 6: Background to Insurance") == "Background to Insurance"
    assert joint_soa.norm_title("Appendix 6: Background to Insurance") == joint_soa.norm_title("appendix 7 background to insurance")


# ------------------------------------------------------------------------------------------------ single SOA
@pytest.mark.parametrize("kind", ["lite", "mda"])
def test_single_soa_references_follow_headings(drafts, kind):
    doc = Document(io.BytesIO(drafts[kind]))
    heads = _headings(doc)
    assert sorted(heads) == list(range(1, len(heads) + 1))
    assert any("Managed Discretionary Account" in t for t in heads.values()) == (kind == "mda")
    assert _check_refs(doc) >= 2


# ------------------------------------------------------------------------------------------------ joint SOA
def test_joint_lite_plus_mda(drafts):
    with tempfile.TemporaryDirectory() as tmp:
        a, b, out = Path(tmp, "a.docx"), Path(tmp, "b.docx"), Path(tmp, "joint.docx")
        a.write_bytes(drafts["lite"])
        b.write_bytes(drafts["mda"])
        rep = joint_soa.assemble([str(a), str(b)], ["Alex Lite", "Blair Mda"], str(out))
        doc = Document(str(out))
    heads = _headings(doc)
    titles = [AN.strip_number(t) for t in heads.values()]
    assert len(titles) == len(set(titles)), f"an appendix appears twice: {titles}"
    assert sorted(heads) == list(range(1, len(heads) + 1))
    assert len(heads) == len(_headings(Document(io.BytesIO(drafts["mda"]))))
    assert not rep["unmapped"]
    assert rep["identical_once"], "identical appendices should be shown once"
    # both partners' references point at the right joint appendix
    assert _check_refs(doc) >= 2
    # the MDA appendix is labelled for the MDA partner only
    paras = doc.paragraphs
    i = next(k for k, p in enumerate(paras) if p.style.name.startswith("Heading 1")
             and "Managed Discretionary Account (MDA)" in p.text and AN.HEAD_RE.match(p.text))
    nxt = next(p.text.strip() for p in paras[i + 1:] if p.text.strip())
    assert nxt == "Blair Mda"
    # labels are flush left
    for p in paras:
        if p.text.strip() in ("Alex Lite", "Blair Mda") and p.style.name.startswith("Heading 2"):
            ind = p._p.find(qn("w:pPr") + "/" + qn("w:ind"))
            assert ind is not None and ind.get(qn("w:left")) == "0" and ind.get(qn("w:firstLine")) == "0"
