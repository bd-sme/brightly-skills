#!/usr/bin/env python3
"""
newsoatool/model_assets.find_factsheet with the client-facing fact sheet names (2026-12-14).

Pearl fact sheets are now named "Pearl Lite <model> - Factsheet", "Pearl X <model> - Factsheet" and
"Pearl Plus <model> - Factsheet" (no SAA / DAA). The old "Pearl X (SAA)" / "Pearl X (DAA)" names are still found as a
fallback. Growth must not pick up High Growth, Pearl Lite must not pick up Pearl Lite ESG, and Archive/ is ignored.

Run: python3 -m pytest tests/test_factsheet_lookup_names.py
"""
import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "newsoatool"))
import model_assets as MA  # noqa: E402

NEW = ["Pearl Lite Balanced", "Pearl Lite Growth", "Pearl Lite High Growth", "Pearl Lite ESG Growth", "Pearl X Growth",
       "Pearl X High Growth", "Pearl X High Conviction", "Pearl Plus Growth", "Pearl Plus Growth Ethical", "Pearl Plus High Growth"]


@pytest.fixture
def folder(tmp_path):
    for n in NEW:
        (tmp_path / f"[30 Nov 2026] {n} - Factsheet.pdf").write_bytes(b"%PDF-1.4")
    (tmp_path / "Archive").mkdir()
    (tmp_path / "Archive" / "[31 July 2026] Pearl X (DAA) Growth - Factsheet (E97524C6).pdf").write_bytes(b"%PDF-1.4")
    return tmp_path


@pytest.mark.parametrize("platform,model,expected", [
    ("Pearl Lite", "Balanced", "Pearl Lite Balanced"),
    ("Pearl Lite (SAA)", "Growth", "Pearl Lite Growth"),
    ("Pearl Lite", "ESG Growth", "Pearl Lite ESG Growth"),
    ("Pearl X", "Growth", "Pearl X Growth"),
    ("Pearl X (DAA)", "High Growth", "Pearl X High Growth"),
    ("Pearl X", "High Conviction", "Pearl X High Conviction"),
    ("Pearl Plus", "Growth", "Pearl Plus Growth"),
    ("Pearl Plus", "Growth Ethical", "Pearl Plus Growth Ethical"),
])
def test_new_names(folder, platform, model, expected):
    got = MA.find_factsheet(platform, model, factsheets_dir=str(folder))
    assert got and os.path.basename(got) == f"[30 Nov 2026] {expected} - Factsheet.pdf"


def test_missing_model_is_none_and_archive_ignored(folder):
    assert MA.find_factsheet("Pearl Lite", "Conservative", factsheets_dir=str(folder)) is None
    assert MA.find_factsheet("Pearl X", "Moderate", factsheets_dir=str(folder)) is None


def test_old_names_still_found(tmp_path):
    for n in ["Pearl X (SAA) Balanced", "Pearl X (DAA) Growth", "Pearl X (DAA) High Growth", "Pearl X (SAA) ESG Growth"]:
        (tmp_path / f"[31 July 2026] {n} - Factsheet (ABCD1234).pdf").write_bytes(b"%PDF-1.4")
    f = lambda p, m: os.path.basename(MA.find_factsheet(p, m, factsheets_dir=str(tmp_path)) or "")
    assert "Pearl X (SAA) Balanced" in f("Pearl Lite", "Balanced")
    assert "Pearl X (DAA) Growth -" in f("Pearl X", "Growth")
    assert "(SAA) ESG Growth" in f("Pearl Lite", "ESG Growth")
    assert f("Pearl Lite", "Growth") == ""          # only the ESG Growth sheet exists for Lite


def test_new_name_wins_over_old(tmp_path):
    (tmp_path / "[31 July 2026] Pearl X (DAA) Balanced - Factsheet.pdf").write_bytes(b"%PDF-1.4")
    (tmp_path / "[30 Nov 2026] Pearl X Balanced - Factsheet.pdf").write_bytes(b"%PDF-1.4")
    got = os.path.basename(MA.find_factsheet("Pearl X", "Balanced", factsheets_dir=str(tmp_path)))
    assert got == "[30 Nov 2026] Pearl X Balanced - Factsheet.pdf"
