#!/usr/bin/env python3
"""
Regression test (2026-11-11, paraplanner): the SOA's needs-analysis explanation must match
the v3.6 Insurance Needs Calculator.

- Life (Strategy A and B) deducts Total Assets INCLUDING superannuation
  ('Life Insurance'!B9/C9 = -'Fact Finder'!B37, Total Assets incl. Super).
- TPD (A and B) deducts Total Assets EXCLUDING superannuation (cash + investments + other).
- DIME includes the $25,000 Funeral/End-of-Life line; Strategy B has no floor at total debts.

The template still said "Net Cover = DIME Total − Existing Life Cover (retained) − Liquid
Savings" and "Superannuation is NOT deducted from Strategy A, by design" (true before v3.6).

Run: python3 -m pytest tests/test_soa_needs_analysis_super_netting.py
"""
import re
import zipfile
from pathlib import Path

TEMPLATE = Path(__file__).resolve().parent.parent / "newsoatool" / "Master_SOA_Template.docx"


def _text():
    x = zipfile.ZipFile(TEMPLATE).read("word/document.xml").decode("utf8")
    return [re.sub(r"<[^>]+>", "", p).replace("&amp;", "&")
            for p in re.findall(r"<w:p[ >].*?</w:p>", x, re.S)]


def test_life_formula_nets_total_assets_including_super():
    paras = _text()
    assert "Net Cover = DIME Total − Existing Life Cover (retained) − Total Assets (incl. Super)" in paras
    assert any("+ Child-Raising Costs + Funeral/End-of-Life Expenses ($25,000)" in p for p in paras)


def test_tpd_formulas_net_assets_excluding_super():
    paras = _text()
    assert any("Existing TPD Cover (retained, inside + outside super) − Total Assets (excl. Super)" in p for p in paras)
    assert any("Existing TPD Cover − Total Assets (excl. Super)" in p for p in paras)


def test_no_stale_super_or_floor_statements():
    body = "\n".join(_text())
    for stale in ("Superannuation is NOT deducted", "Why does Strategy A not net off super",
                  "Unlike Strategy A, Strategy B's asset offset includes superannuation",
                  "− Liquid Savings", "Accessible Savings", "Cash/Offset Account (incl. Superannuation)",
                  "floored at total debts", "floored at Total Debts", "same formula and floor",
                  "if the client had no other assets to draw on"):
        assert stale not in body, f"stale needs-analysis wording still in the template: {stale!r}"


def test_no_empty_table_cells():
    """Removing the old 'Why does Strategy A not net off super' box paragraph left an empty
    one-cell table; a <w:tc> with no <w:p> is a Word 'corrupted file' trigger."""
    from lxml import etree
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    root = etree.fromstring(zipfile.ZipFile(TEMPLATE).read("word/document.xml"))
    assert not [tc for tc in root.iter(W + "tc") if tc.find(W + "p") is None]


def test_income_replacement_default_is_5_years():
    """v3.6: income replacement is a flat 5 years for all clients ('Fact Finder'!D6), for
    Life and TPD — not years to retirement."""
    body = "\n".join(_text())
    assert "years to retirement × gross" not in body
    assert "years remaining to their stated retirement age" not in body
    assert "years to the client's stated retirement age" not in body
    assert "(default: 5 years for all clients;" in body
