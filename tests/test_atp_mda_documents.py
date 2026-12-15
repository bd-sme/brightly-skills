"""Owner, 23 Nov 2026: Pearl Lite (non-MDA) SOAs don't name the "MDA Contract and Investment Program" in the ATP
acknowledgement; Pearl X / Plus (MDA) SOAs still do. Port of the klyp fix."""
import io
import os
import sys

import pytest
from docx import Document

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
TEMPLATE = os.path.join(ROOT, "newsoatool", "Master_SOA_Template.docx")
sys.path.insert(0, os.path.join(ROOT, "newsoatool"))
sys.path.insert(0, os.path.join(ROOT, "shared"))
import soatool  # noqa: E402


@pytest.mark.parametrize("platform,mda", [("Pearl Lite", False), ("Pearl Lite (SAA)", False), ("Pearl X", True),
                                          ("Pearl X (DAA)", True), ("Pearl Plus", True), ("", True)])
def test_atp_names_the_mda_contract_only_for_an_mda(platform, mda):
    tail = soatool.atp_documents_tail(platform)
    assert ("MDA Contract and Investment Program" in tail) == mda
    assert "Supplementary Financial Services Guide (FSG)" in tail and tail.endswith(".")
    assert soatool.is_mda_platform(platform) == mda


@pytest.mark.parametrize("template", [TEMPLATE, os.path.join(ROOT, "newsoatool", "practices", "prosperum", "Master_SOA_Template.docx")])
def test_atp_acknowledgement_is_filled_in_the_built_soa(template):
    cells = " ".join(c.text for tb in Document(template).tables for c in tb._cells)
    assert "recommended in this SoA{{ATPDocumentsTail}}" in cells and "MDA Contract and Investment Program." not in cells
    for platform, want, mda in (("Pearl Lite", "in this SoA and Supplementary Financial Services Guide (FSG).", False),
                                ("Pearl X", "Supplementary Financial Services Guide (FSG), and MDA Contract and Investment Program.", True)):
        out, _ = soatool.process_soa(open(template, "rb").read(), {"{{ATPDocumentsTail}}": soatool.atp_documents_tail(platform)}, {})
        built = " ".join(c.text for tb in Document(io.BytesIO(out.getvalue())).tables for c in tb._cells)
        sentence = next(x for x in built.split("I have read, understood, and retained copies")[1:] if "Product Disclosure" in x)
        assert want in sentence and "{{ATPDocumentsTail}}" not in built
        assert ("MDA Contract" in sentence.split(".")[0]) == mda
