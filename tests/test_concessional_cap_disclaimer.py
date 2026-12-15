#!/usr/bin/env python3
"""
Regression test (2026-11-06, adviser request): the concessional-cap disclaimer.

Old: "… are close to the concessional contribution cap of $30,000 …", with the cap
hard-coded and shown when SG alone was >= $27,000, ignoring salary sacrifice (a client
on $250k with $10,400 salary sacrifice, $40,400 in total, was told he was "close to" it).

New: the adviser's wording, filled with this year's cap, the financial year and the
carry-forward test date, shown when SG + salary sacrifice + personal deductible
contributions EXCEED the cap.

Run: python3 -m pytest tests/test_concessional_cap_disclaimer.py
"""
import io
import sys
import tempfile
from datetime import date
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402
from docx import Document  # noqa: E402

TEMPLATE = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
EXPECTED = (
    "Your current super contributions (SGC and salary sacrifice/personal deductible contributions) "
    "for the financial year 2026/27 is expected to exceed the concessional contribution cap of "
    "$32,500. Contributions above the cap are taxed at your marginal tax rate (with a 15% offset "
    "for contributions tax already paid), so they offer no tax benefit, and we recommend keeping "
    "your contributions within the cap. If you wish to contribute more, you may be able to use the "
    "carry forward rule to access unused concessional cap amounts from the previous five years, "
    "provided your total super balance was under $500,000 on 30 June 2026."
)


def _read(salary, salsac=None, pdc=None, sg="12%"):
    from openpyxl import Workbook
    wb = Workbook()
    ff = wb.active
    ff.title = "Fact Finder"
    ff.cell(row=11, column=2, value="Test")
    ff.cell(row=13, column=2, value="Client")
    ff.cell(row=45, column=2, value="Single")
    if salary is not None:
        ff.cell(row=32, column=2, value=salary)
    ff.cell(row=34, column=2, value=sg)
    if salsac is not None:
        ff.cell(row=35, column=2, value=salsac)
    if pdc is not None:
        ff.cell(row=36, column=2, value=pdc)
    wb.create_sheet("Type Here").append(["", "Field", "Information"])
    wb.create_sheet("Insurance Inputs").append(["Field", "Value"])
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "ff.xlsx"
        wb.save(p)
        return soatool.read_fact_finder(p.read_bytes(), "Balanced", False, platform="Pearl X")


@pytest.mark.parametrize("salary,salsac,pdc,shown", [
    (250000, 10400, None, True),    # the screenshot case: $30,000 SG + $10,400 = $40,400
    (200000, None, None, False),    # $24,000 SG alone, under the cap
    (230000, None, None, False),    # $27,600 SG: the OLD rule showed "close to"; within cap, so hidden
    (200000, 5000, 4000, True),     # $24,000 + $9,000 = $33,000 > $32,500
    (None, 20000, None, False),     # no salary on file: never guessed
])
def test_shown_only_when_total_exceeds_cap(salary, salsac, pdc, shown, monkeypatch):
    monkeypatch.setattr(soatool, "concessional_cap", lambda today=None: ("2026/27", 32_500))
    _, cond = _read(salary, salsac, pdc)
    assert cond["DeleteIfConcessionalWithinCap"] is (not shown)
    assert "DeleteIfSuperContributionsBelow27k" not in cond


def test_carry_forward_year_is_30_june_before_the_fy():
    assert soatool.concessional_cap(date(2026, 11, 6))[0] == "2026/27"
    assert soatool.concessional_cap(date(2027, 3, 1))[0][:4] == "2026"


def test_template_fills_to_the_adviser_wording(monkeypatch):
    monkeypatch.setattr(soatool, "concessional_cap", lambda today=None: ("2026/27", 32_500))
    data, cond = _read(250000, 10400)
    for k in ("{{ConcessionalCap}}", "{{ConcessionalCapYear}}", "{{CarryForwardTestYear}}"):
        assert data[k], k
    out, _missing = soatool.process_soa(
        TEMPLATE.read_bytes(),
        {k: data[k] for k in ("{{ConcessionalCap}}", "{{ConcessionalCapYear}}", "{{CarryForwardTestYear}}")},
        {"DeleteIfConcessionalWithinCap": False})
    text = [p.text for p in Document(io.BytesIO(out.getvalue())).paragraphs]
    assert EXPECTED in text
    assert not any("close to the concessional contribution cap" in t for t in text)

    out, _ = soatool.process_soa(TEMPLATE.read_bytes(), {}, {"DeleteIfConcessionalWithinCap": True})
    text = "\n".join(p.text for p in Document(io.BytesIO(out.getvalue())).paragraphs)
    assert "expected to exceed the concessional contribution cap" not in text
