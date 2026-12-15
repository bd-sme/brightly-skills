#!/usr/bin/env python3
"""
Builds the synthetic SOA draft and Ongoing Fee Agreement (OFA) by driving the REAL
newsoatool._run_generate() pipeline (the same one "run newsoatool on [client]" calls)
against the Whitfield synthetic client folder — not a hand-rolled partial
reimplementation. This exercises KYC-goal merging, the OMNILife quote parser,
CurrentInsurer/entity-model resolution, commission, fee comparison, and every other
piece of config-driven wiring exactly as a real run would, so the fixture's flag/
bracket/brace counts are a genuine measure of the fill engine's coverage — not an
artifact of a thin test harness skipping most of the real pipeline.
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[3]
NEWSOATOOL_DIR = REPO_ROOT / "newsoatool"

sys.path.insert(0, str(NEWSOATOOL_DIR))
import soatool  # noqa: E402


def build(client_folder, scenario_num="2"):
    client_folder = Path(client_folder)
    output_dir = client_folder / "Brightly"

    fee_scenario_path = client_folder / "_fee_scenario.json"

    config = {
        "client_folder": str(client_folder),
        "risk_profile": "High Growth",
        "platform": "Pearl X",
        "model": "High Growth",
        "scenario": scenario_num,
        "no_salsac": True,       # case.py: salary sacrifice explicitly out of scope
        "current_option": "MySuper Growth",       # case.py super_fund_1.investment_option
        "current_5yr_return": "7.8% p.a.",         # case.py super_fund_1.five_yr_return_pct
        "output_dir": str(output_dir),
        "goals": {},  # let KYC-note goals fill in (real pipeline behaviour)
    }
    if fee_scenario_path.exists():
        # Explicit scenario (built by build_fee_workbook.py from case.py, with custom_fees
        # for Mercer Super Trust) — avoids the auto-derive fee comparison's product-key
        # lookup, which can't confidently match a fund name that isn't in
        # platform_fees.json and would otherwise leave the fee tables unresolved.
        config["fee_scenario"] = str(fee_scenario_path)

    soatool._run_generate(config)

    soa_candidates = sorted(output_dir.glob("SOA_Draft_*.docx"), key=lambda p: p.stat().st_mtime)
    ofa_candidates = sorted(output_dir.glob("OFA_Draft_*.docx"), key=lambda p: p.stat().st_mtime)
    if not soa_candidates:
        raise RuntimeError(f"_run_generate did not produce an SOA draft in {output_dir}")
    if not ofa_candidates:
        raise RuntimeError(f"_run_generate did not produce an OFA draft in {output_dir}")

    return {"soa_path": soa_candidates[-1], "ofa_path": ofa_candidates[-1]}


if __name__ == "__main__":
    folder = sys.argv[1] if len(sys.argv) > 1 else "tests/fixtures/synthetic/whitfield"
    result = build(folder)
    print(f"SOA written: {result['soa_path']}")
    print(f"OFA written: {result['ofa_path']}")
