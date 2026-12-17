#!/usr/bin/env python3
"""Models with no PDS/TMD rows in pdstmd_library.json get the owner-approved sentence in
Appendix 6 instead of leftover markers / adviser prompts (17 Dec 2026)."""
import os
import sys

import docx

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "newsoatool"))
import platform_library as pl  # noqa: E402

MASTER = os.path.join(ROOT, "newsoatool", "Master_SOA_Template.docx")


def _text(doc):
    return "\n".join(p.text for p in doc.paragraphs)


def test_missing_model_gets_sentence():
    for plat, model in (("Pearl X", "Conservative"), ("Pearl Lite", "Moderate"),
                        ("Pearl Plus", "High Conviction")):
        doc = docx.Document(MASTER)
        assert pl.insert_pdstmd(doc, plat, model) == (0, 0)
        t = _text(doc)
        assert "{{ModelPDSTable}}" not in t and "{{ModelTMDTable}}" not in t, (plat, model)
        assert t.count(pl.NO_TABLE_TEXT) == 1, (plat, model)
        # sits directly under the Appendix 6 heading
        paras = [p.text for p in doc.paragraphs]
        i = paras.index(pl.NO_TABLE_TEXT)
        assert paras[i - 1].startswith("Appendix 6"), paras[i - 1]


def test_library_model_still_gets_tables():
    doc = docx.Document(MASTER)
    n_tables = len(doc.tables)
    pds, tmd = pl.insert_pdstmd(doc, "Pearl X", "Balanced")
    assert pds == 1 and tmd == 1
    assert pl.NO_TABLE_TEXT not in _text(doc)
    assert len(doc.tables) == n_tables + 2
