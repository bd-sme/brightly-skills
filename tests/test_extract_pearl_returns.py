#!/usr/bin/env python3
"""
newsoatool/tools/extract_pearl_returns.py (2026-12-14, 30 Nov 2026 Pearl fact sheets).

  - "Pearl Plus Growth Ethical" gets its own key instead of overwriting "Pearl Plus|Growth";
  - the fact sheet date in the file name is kept as "as_at";
  - two live sheets for the same model stop the run (the older one belongs in Archive/);
  - the output goes next to soatool.py, which is where soatool reads it;
  - the bundled pearl_returns.json is complete and internally consistent.

Run: python3 -m pytest tests/test_extract_pearl_returns.py
"""
import importlib.util
import json
import sys
from pathlib import Path

import fitz
import pytest

ROOT = Path(__file__).resolve().parent.parent
TOOL = ROOT / "newsoatool" / "tools" / "extract_pearl_returns.py"
spec = importlib.util.spec_from_file_location("extract_pearl_returns", TOOL)
X = importlib.util.module_from_spec(spec)
spec.loader.exec_module(X)


def _sheet(path, five_year, fee):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((40, 60), f"Key Model Facts Mgt Fee {fee}% p.a.", fontsize=9)
    page.insert_text((40, 80), f"Performance Summary 1 Year 3.42% 5.90% 5 Years {five_year}% 5.94%", fontsize=9)
    doc.save(path)


def _run(tmp_path, monkeypatch, sheets):
    d = tmp_path / "Pearl Factsheets"
    d.mkdir()
    for name, ret, fee in sheets:
        _sheet(d / name, ret, fee)
    out = tmp_path / "pearl_returns.json"
    monkeypatch.setattr(X, "OUT", str(out))
    monkeypatch.setattr(sys, "argv", ["extract_pearl_returns.py", str(d)])
    X.main()
    return json.loads(out.read_text(encoding="utf-8"))


def test_growth_ethical_does_not_overwrite_growth(tmp_path, monkeypatch):
    lib = _run(tmp_path, monkeypatch, [("[30 Nov 2026] Pearl Plus Growth - Factsheet.pdf", "8.36", "0.77"),
                                       ("[30 Nov 2026] Pearl Plus Growth Ethical - Factsheet.pdf", "7.91", "0.77"),
                                       ("[30 Nov 2026] Pearl X (DAA) High Conviction - Factsheet.pdf", "10.99", "0.55"),
                                       ("[30 Nov 2026] Pearl X (SAA) ESG Growth - Factsheet.pdf", "5.67", "0.55"),
                                       ("[30 Nov 2026] Pearl Lite Balanced - Factsheet.pdf", "6.45", "0.30"),
                                       ("[30 Nov 2026] Pearl X Growth - Factsheet.pdf", "8.17", "0.55"),
                                       ("[30 Nov 2026] Pearl Lite ESG Moderate - Factsheet.pdf", "3.79", "0.55")])
    assert lib["Pearl Plus|Growth"] == {"return_5yr": 8.36, "mgt_fee": 0.77, "as_at": "2026-11-30"}
    assert lib["Pearl Plus|Growth Ethical"]["return_5yr"] == 7.91
    assert lib["Pearl X|High Conviction"]["return_5yr"] == 10.99
    assert not any("ESG" in k for k in lib), "ESG sheets are not in the master matrix"
    assert lib["Pearl Lite|Balanced"]["return_5yr"] == 6.45          # client-facing names (no SAA / DAA)
    assert lib["Pearl X|Growth"]["return_5yr"] == 8.17


def test_two_live_sheets_for_one_model_stop_the_run(tmp_path, monkeypatch):
    with pytest.raises(SystemExit):
        _run(tmp_path, monkeypatch, [("[31 July 2026] Pearl X (DAA) Balanced - Factsheet.pdf", "6.63", "0.55"),
                                     ("[30 Nov 2026] Pearl X (DAA) Balanced - Factsheet.pdf", "6.50", "0.55")])


@pytest.mark.parametrize("name,expected", [("[30 Nov 2026] Pearl Plus Growth - Factsheet.pdf", "2026-11-30"),
                                           ("[31 July 2026] Pearl X (DAA) Balanced - Factsheet (9CEF3E68).pdf", "2026-07-31"),
                                           ("Pearl X Balanced - Factsheet.pdf", None)])
def test_as_at_from_file_name(name, expected):
    assert X.as_at(name) == expected


def test_output_path_is_where_soatool_reads_it():
    assert Path(X.OUT) == ROOT / "newsoatool" / "pearl_returns.json"


def test_bundled_returns_are_complete():
    lib = json.loads((ROOT / "newsoatool" / "pearl_returns.json").read_text(encoding="utf-8"))
    fees = {"Pearl Lite": 0.30, "Pearl X": 0.55, "Pearl Plus": 0.77}
    for plat in fees:
        for model in ("Conservative", "Moderate", "Balanced", "Growth", "High Growth", "High Conviction"):
            e = lib[f"{plat}|{model}"]
            assert e["mgt_fee"] == fees[plat], (plat, model)
            assert 2 < e["return_5yr"] < 15, (plat, model)
    assert len({e.get("as_at") for e in lib.values()}) == 1, "all entries should come from one set of fact sheets"
