"""Morningstar Super Screener export as an extra fee source (licensed data, never committed).
Holdings resolve from it by APIR code, or by exact option name via `super_option`, only
after the curated table and the Morningstar bulk file. Uses a synthetic export."""
import importlib
import sys
from pathlib import Path

import openpyxl
import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "client-fee-comparison" / "scripts"
sys.path.insert(0, str(SCRIPTS))

HEADER = ["Ticker", "Investment Name", "APIR Code", "TCR (P)", "Investment Management Fee",
          "Legal Type", "Morningstar Category"]
ROWS = [
    ["9001", "Examplesuper Balanced Sup", None, 0.67, 0.40, "Superannuation Fund", "Multisector Growth"],
    ["9002", "Examplesuper Balanced Pen", None, None, 0.31, "Allocated Pension", "Multisector Growth"],
    ["9003", "Sample Wrap - Fixed Interest", "ZZZ0001AU", 1.14, 1.11, "Superannuation Fund", "Bonds"],
    ["9004", "No Fee Option", "ZZZ0002AU", None, None, "Superannuation Fund", "Cash"],
]


def _export(folder, date="2026-11-03", rows=ROWS):
    folder.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(HEADER)
    for r in rows:
        ws.append(r)
    p = folder / f"Morningstar_Super_Screener_{date}.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def mods(tmp_path, monkeypatch):
    monkeypatch.setenv("BRIGHTLY_SUPERFUND_PDS", str(tmp_path / "pds"))
    monkeypatch.delenv("BRIGHTLY_SUPER_SCREENER", raising=False)
    # keep the real synced SharePoint folder out of reach
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    import super_screener
    import calc_fees
    super_screener = importlib.reload(super_screener)
    calc_fees = importlib.reload(calc_fees)
    return super_screener, calc_fees


def test_newest_export_parsed_tcr_then_mgmt(tmp_path, mods):
    ss, _ = mods
    _export(tmp_path / "pds", "2026-08-01", rows=ROWS[:1])
    newest = _export(tmp_path / "pds", "2026-11-03")
    assert ss.find_super_screener() == newest
    t = ss.load_super_screener()
    assert t["as_at"] == "2026-11-03"
    assert t["by_name"]["examplesuper balanced sup"]["icr_pct"] == pytest.approx(0.0067)
    pen = t["by_name"]["examplesuper balanced pen"]
    assert pen["icr_pct"] == pytest.approx(0.0031) and pen["fee_basis"].startswith("management fee")
    assert t["by_apir"]["ZZZ0001AU"]["icr_pct"] == pytest.approx(0.0114)
    assert "ZZZ0002AU" not in t["by_apir"]  # no fee figure -> not usable


def test_resolve_by_super_option_name_and_apir(tmp_path, mods):
    _, cf = mods
    _export(tmp_path / "pds")
    out = cf.resolve_investments([
        {"super_option": "  EXAMPLESUPER   balanced sup ", "weight": 0.5},
        {"code": "zzz0001au", "weight": 0.5},
    ])
    assert out[0]["icr_pct"] == pytest.approx(0.0067)
    assert out[0]["name"] == "Examplesuper Balanced Sup"
    assert "Super Screener" in out[0]["_source"] and "2026-11-03" in out[0]["_source"]
    assert out[1]["icr_pct"] == pytest.approx(0.0114)


def test_bulk_morningstar_and_verified_curated_still_win(tmp_path, mods, monkeypatch):
    _, cf = mods
    _export(tmp_path / "pds")
    monkeypatch.setattr(cf, "load_mstar", lambda: {"ZZZ0001AU": {"name": "Bulk", "icr_pct": 0.009,
                                                                 "fee_basis": "TCR prospective (Morningstar)"}})
    assert cf.resolve_investments([{"code": "ZZZ0001AU", "weight": 1}])[0]["icr_pct"] == pytest.approx(0.009)
    monkeypatch.setattr(cf, "load_holdings", lambda: {"ZZZ0001AU": {"name": "Curated", "icr_pct": 0.008,
                                                                    "verified": "2026-12-01"}})
    assert cf.resolve_investments([{"code": "ZZZ0001AU", "weight": 1}])[0]["icr_pct"] == pytest.approx(0.008)
    # explicit figure from the PDS always wins
    assert cf.resolve_investments([{"code": "ZZZ0001AU", "icr_pct": 0.005, "weight": 1}])[0]["icr_pct"] == 0.005


def test_unknown_option_error_points_to_search(tmp_path, mods):
    _, cf = mods
    _export(tmp_path / "pds")
    with pytest.raises(KeyError, match="super_screener.py search"):
        cf.resolve_investments([{"super_option": "Examplesuper Balancd Sup", "weight": 1}])


def test_no_export_reachable(tmp_path, mods):
    ss, cf = mods
    assert ss.find_super_screener() is None
    assert ss.load_super_screener()["by_name"] == {}
    with pytest.raises(KeyError, match="Super Screener export \\(none found\\)"):
        cf.resolve_investments([{"super_option": "Examplesuper Balanced Sup", "weight": 1}])
