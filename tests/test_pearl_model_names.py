#!/usr/bin/env python3
"""
Regression guard: client documents name the Pearl models ONLY as Pearl Lite, Pearl X and
Pearl Plus (Brightday, 2026-11-06). SAA / DAA are DASH and fact-sheet labels
("Pearl X (SAA)" = Pearl Lite, "Pearl X (DAA)" = Pearl X) and must not reach an SOA.

newsoatool used to build {{PlatformName}} / {{RecommendedProduct}} as "Pearl X (DAA)" /
"Pearl Lite (SAA)". qacheck E4 now flags any SAA/DAA label left in a document's text.

Run: python3 -m pytest tests/test_pearl_model_names.py
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "soa-compliance-check" / "scripts"))
import soatool  # noqa: E402
import automated_checks as ac  # noqa: E402
from docx import Document  # noqa: E402
import pytest  # noqa: E402


@pytest.mark.parametrize("platform,want", [
    ("Pearl X", "Pearl X"), ("Pearl X (DAA)", "Pearl X"), ("Pearl X DAA", "Pearl X"),
    ("Pearl X High Conviction", "Pearl X"), ("", "Pearl X"),
    ("Pearl Lite", "Pearl Lite"), ("Pearl Lite (SAA)", "Pearl Lite"), ("Pearl X (SAA)", "Pearl Lite"),
    ("Pearl X SAA", "Pearl Lite"), ("Pearl Plus", "Pearl Plus"),
])
def test_display_name(platform, want):
    assert soatool.pearl_display_name(platform) == want


def test_soa_names_come_from_pearl_display_name():
    src = (REPO_ROOT / "newsoatool" / "soatool.py").read_text(encoding="utf-8")
    assert "_disp = pearl_display_name(" in src
    # Code only: drop comments and the pearl_display_name docstring that explains the labels.
    code = "\n".join(l.split("#")[0] for l in src.splitlines())
    code = code.replace('Pearl Lite, "Pearl X (DAA)" is Pearl X', "")
    for bad in ('"Pearl Lite (SAA)', '"Pearl X (DAA)', 'f"Pearl Lite (SAA)'):
        assert bad not in code, f"newsoatool still builds a client-facing name with {bad!r}"


def _doc(*paras):
    d = Document()
    for p in paras:
        d.add_paragraph(p)
    return d


@pytest.mark.parametrize("text,suggest", [
    ("We recommend the Pearl X (DAA) High Growth portfolio.", "Pearl X High Growth"),
    ("Your comparison is Pearl Lite (SAA) Balanced.", "Pearl Lite Balanced"),
    ("Pearl X SAA Model Fee", "Pearl Lite Model Fee"),
])
def test_e4_flags_saa_daa(text, suggest):
    r = ac.check_e4(_doc(text))
    assert [x["status"] for x in r] == ["FLAG"], r
    assert suggest in r[0]["message"], r[0]["message"]


def test_e4_passes_clean_names():
    r = ac.check_e4(_doc("We recommend the Pearl X High Growth portfolio.",
                         "Pearl Lite and Pearl Plus were also considered."))
    assert [x["status"] for x in r] == ["PASS"]


def test_pds_tmd_titles_use_pearl_names():
    """The PDS/TMD reference tables (pdstmd_library.json) are titled with the entry's own
    model — no SAA/DAA, and the Pearl Lite Balanced PDS no longer says Pearl X (DAA)."""
    import json
    import re
    from lxml import etree
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    lib = json.loads((REPO_ROOT / "newsoatool" / "pdstmd_library.json").read_text(encoding="utf-8"))
    for key, entry in lib.items():
        for kind, xml in entry.items():
            paras = ["".join(p.itertext()) for p in etree.fromstring(xml.encode("utf-8")).iter(W + "p")]
            assert not re.search(r"\b(SAA|DAA)\b", " ".join(paras)), (key, kind)
            title = next(t for t in paras if "Super Investments" in t)
            assert title.startswith(key.split("|")[0] + " "), (key, kind, title)
