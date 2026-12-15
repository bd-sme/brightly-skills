"""Morningstar ETF/LIC export ("Morningstar <date>.xlsx") as an extra fee source (licensed;
never committed). Fallback after the curated table and the Morningstar bulk file; 0% is
treated as missing (the export shows blanks as 0 for some ETFs). Synthetic export."""
import importlib
import sys
from pathlib import Path

import openpyxl
import pytest

SCRIPTS = Path(__file__).resolve().parents[1] / "client-fee-comparison" / "scripts"
sys.path.insert(0, str(SCRIPTS))

ETF_H = ["Name", "Ticker", "Exchange", "Investment Management Fee (%)", "Morningstar Category"]
LIC_H = ["Name", "Symbol", "Market", "Morningstar Category", "Investment Management Fee(%)", "Ongoing Charge (%)"]


def _export(folder, date="2026-11-03"):
    folder.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, header, rows in (
        ("MIS", LIC_H, [["Example Listed Trust", "ZZT", "ASX", "Equity", 0.9, None]]),
        ("LIC", LIC_H, [["Example Investment Co", "ZZL", "ASX", "Equity", 0.5, 0.24],
                        ["No Fee Co", "ZZN", "ASX", "Equity", None, None]]),
        ("ETF", ETF_H, [["Example Shares ETF", "ZZE", "ASX", 0.85, "Equity"],
                        ["Blank Fee ETF", "ZZB", "ASX", 0.0, "Equity"]]),
    ):
        ws = wb.create_sheet(title)
        ws.append(header)
        for r in rows:
            ws.append(r)
    p = folder / f"Morningstar {date}.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def mods(tmp_path, monkeypatch):
    monkeypatch.setenv("BRIGHTLY_SUPERFUND_PDS", str(tmp_path / "pds"))
    for v in ("BRIGHTLY_LISTED_EXPORT", "BRIGHTLY_SUPER_SCREENER"):
        monkeypatch.delenv(v, raising=False)
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: tmp_path / "home"))
    import listed_export
    import calc_fees
    listed_export = importlib.reload(listed_export)
    calc_fees = importlib.reload(calc_fees)
    monkeypatch.setattr(calc_fees, "load_mstar", lambda: {})
    monkeypatch.setattr(calc_fees, "load_holdings", lambda: {})
    return listed_export, calc_fees


def test_newest_export_and_fee_basis(tmp_path, mods):
    le, _ = mods
    _export(tmp_path / "pds", "2026-08-01")
    newest = _export(tmp_path / "pds", "2026-11-03")
    (tmp_path / "pds" / "Morningstar_Super_Screener_2026-12-01.xlsx").write_bytes(b"")  # not this export
    assert le.find_listed_export() == newest
    t = le.load_listed_export()["by_code"]
    assert t["ZZE"]["icr_pct"] == pytest.approx(0.0085) and t["ZZE"]["type"] == "etf"
    assert t["ZZL"]["icr_pct"] == pytest.approx(0.0024) and "ongoing charge" in t["ZZL"]["fee_basis"]
    assert t["ZZT"]["icr_pct"] == pytest.approx(0.009) and "management fee" in t["ZZT"]["fee_basis"]
    assert "ZZB" not in t  # 0% = blank
    assert "ZZN" not in t


def test_resolves_as_fallback(tmp_path, mods, monkeypatch):
    _, cf = mods
    _export(tmp_path / "pds")
    out = cf.resolve_investments([{"ticker": "zze", "weight": 0.5}, {"code": "ZZL", "weight": 0.5}])
    assert [round(i["icr_pct"], 6) for i in out] == [0.0085, 0.0024]
    assert "ETF export" in out[0]["_source"] and "2026-11-03" in out[0]["_source"]
    assert "LIC export" in out[1]["_source"]
    monkeypatch.setattr(cf, "load_mstar", lambda: {"ZZE": {"name": "Bulk", "icr_pct": 0.007,
                                                           "fee_basis": "management fee (Morningstar)"}})
    assert cf.resolve_investments([{"ticker": "ZZE", "weight": 1}])[0]["icr_pct"] == pytest.approx(0.007)


def test_zero_fee_etf_not_used_and_error_lists_sources(tmp_path, mods):
    _, cf = mods
    _export(tmp_path / "pds")
    with pytest.raises(KeyError, match="ETF/LIC export"):
        cf.resolve_investments([{"ticker": "ZZB", "weight": 1}])


def test_no_export_reachable(tmp_path, mods):
    le, _ = mods
    assert le.find_listed_export() is None
    assert le.load_listed_export()["by_code"] == {}
