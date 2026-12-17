#!/usr/bin/env python3
"""
Portfolio holdings source (2026-10-20): the SOA holdings table reads the latest
dated "Portfolio Holdings <Month> <Year>.xlsx" in the Admin templates folder
("Templates/SOA Tables (Needs analysis is here)"), e.g. "Portfolio Holdings Sep
2026.xlsx", and falls back to the bundled copy when that folder can't be read.

Run: python3 tests/test_portfolio_holdings_latest.py
"""
import importlib
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))

import build_holdings  # noqa: E402

BUNDLED = REPO_ROOT / "newsoatool" / "Portfolio Holdings.xlsx"


def _fresh():
    """Reload so the once-per-run resolution starts clean, with no real folders searched."""
    bh = importlib.reload(build_holdings)
    bh._SOA_TABLES_DIRS = []
    return bh


def test_picks_latest_dated_workbook(failures):
    bh = _fresh()
    with tempfile.TemporaryDirectory() as d:
        names = ["Portfolio Holdings.xlsx", "Portfolio Holdings Aug 2026.xlsx",
                 "Portfolio Holdings Sep 2026.xlsx", "Portfolio Holdings Dec 2025.xlsx",
                 "Portfolio Holdings - Copy.xlsx", "Brightday Melbourne Portfolio Holdings.xlsx",
                 "~$Portfolio Holdings Oct 2026.xlsx", "Portfolio Holdings Foo 2027.xlsx"]
        for n in names:
            shutil.copy(BUNDLED, os.path.join(d, n))
            time.sleep(0.01)
        os.makedirs(os.path.join(d, "Archive"))
        shutil.copy(BUNDLED, os.path.join(d, "Archive", "Portfolio Holdings Dec 2026.xlsx"))
        got = os.path.basename(bh._latest_in(d) or "")
        if got != "Portfolio Holdings Sep 2026.xlsx":
            failures.append(f"expected 'Portfolio Holdings Sep 2026.xlsx', got {got!r}")
        shutil.copy(BUNDLED, os.path.join(d, "Portfolio Holdings October 2026.xlsx"))
        got = os.path.basename(bh._latest_in(d) or "")
        if got != "Portfolio Holdings October 2026.xlsx":
            failures.append(f"a newer month (full month name) must win, got {got!r}")


def test_env_folder_and_fallback(failures):
    bh = _fresh()
    with tempfile.TemporaryDirectory() as d:
        shutil.copy(BUNDLED, os.path.join(d, "Portfolio Holdings Sep 2026.xlsx"))
        os.environ["BRIGHTDAY_SOA_TABLES"] = d
        try:
            if os.path.basename(bh._xlsx()) != "Portfolio Holdings Sep 2026.xlsx":
                failures.append(f"BRIGHTDAY_SOA_TABLES folder not used: {bh._xlsx()}")
        finally:
            del os.environ["BRIGHTDAY_SOA_TABLES"]
    bh = _fresh()
    if os.path.normcase(bh._xlsx()) != os.path.normcase(str(BUNDLED)):
        failures.append(f"with no live folder it must fall back to the bundled copy, got {bh._xlsx()}")


def test_bundled_copy_is_current(failures):
    bh = _fresh()
    eg = bh.read_holdings("Pearl Plus", "Ethical Growth", str(BUNDLED))
    if not eg or abs(sum(w for _, w in eg) - 1) > 0.002:
        failures.append("bundled copy must carry the Pearl Plus Ethical Growth model (weights summing to 100%)")
    mod = str(bh.read_holdings("Pearl Plus", "Moderate", str(BUNDLED)))
    if "Perpetual Diversified Income" not in mod or "PIMCO EQT" in mod:
        failures.append("bundled copy must be the Dec 2026 workbook (post-rebalance: Perpetual in, PIMCO out)")
    if not bh.read_holdings("Pearl Lite", "Conservative", str(BUNDLED)):
        failures.append("bundled copy must carry the Lite Conservative tab added in Dec 2026")


def test_ethical_model_found_under_either_name(failures):
    """The fact sheets call it "Growth Ethical"; the workbook tab is "Pearl Plus Ethical Growth" (2026-12-17)."""
    bh = _fresh()
    a = bh.read_holdings("Pearl Plus", "Ethical Growth", str(BUNDLED))
    b = bh.read_holdings("Pearl Plus", "Growth Ethical", str(BUNDLED))
    if not a or a != b:
        failures.append("'Growth Ethical' must read the same tab as 'Ethical Growth'")
    # Dec 2026 rebalance retired Pearl Plus Ethical High Growth: it must not silently
    # fall back to another model's holdings.
    if bh.read_holdings("Pearl Plus", "High Growth Ethical", str(BUNDLED)):
        failures.append("retired 'High Growth Ethical' must not resolve to another tab")
    if bh.read_holdings("Pearl Plus", "Growth", str(BUNDLED)) == a:
        failures.append("plain Growth must not read the Ethical tab")


def main():
    failures = []
    for t in (test_picks_latest_dated_workbook, test_env_folder_and_fallback, test_bundled_copy_is_current,
              test_ethical_model_found_under_either_name):
        t(failures)
    if failures:
        print("FAIL: portfolio holdings source tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: portfolio holdings source tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
