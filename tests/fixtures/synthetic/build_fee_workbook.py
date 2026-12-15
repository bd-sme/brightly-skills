#!/usr/bin/env python3
"""
Builds the synthetic fee comparison workbook by driving the REAL
client-fee-comparison/scripts/build_workbook.py from a scenario JSON derived from
case.py (current: Mercer Super Trust; recommended: DASH + Pearl X High Growth).
"""
import json
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from case import CASE

REPO_ROOT = Path(__file__).resolve().parents[3]
BUILD_WORKBOOK = REPO_ROOT / "client-fee-comparison" / "scripts" / "build_workbook.py"


def build_scenario():
    c, f1 = CASE["client"], CASE["super_fund_1"]
    full_name = f"{c['first_name']} {c['last_name']}"
    balance = f1["balance"]
    return {
        "client": full_name,
        "columns": [
            {
                "label": f"Current — {f1['name']}",
                "accounts": [{
                    "product": f1["name"],
                    "balance": balance,
                    "account_type": f1["fund_type"],
                    "custom_fees": {
                        "name": f1["name"],
                        "admin_tiers": [{"up_to": None, "rate": 0.005}],
                        "fixed_fee_pa": 78,
                    },
                    "investments": [{"name": f1["investment_option"], "weight": 1.0, "icr_pct": 0.0058}],
                }],
            },
            {
                "label": "Recommended — DASH Super Simplifier",
                "accounts": [{
                    "product": "dash_super_simplifier",
                    "balance": balance,
                    "pearl_portfolio": f"{CASE['platform_recommendation']} {CASE['model_recommendation']}",
                    "adviser_fees": {"ongoing_pct": 0.011},
                }],
            },
        ],
    }


def build(out_dir):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    scenario = build_scenario()
    scenario_path = out_dir / "_fee_scenario.json"
    scenario_path.write_text(json.dumps(scenario, indent=2), encoding="utf-8")

    out_xlsx = out_dir / "Fee Comparison - Marcus Whitfield.xlsx"
    subprocess.run(
        [sys.executable, str(BUILD_WORKBOOK), str(scenario_path), str(out_xlsx)],
        check=True,
    )
    return out_xlsx


if __name__ == "__main__":
    dest_dir = sys.argv[1] if len(sys.argv) > 1 else "tests/fixtures/synthetic/whitfield"
    p = build(dest_dir)
    print(f"Fee workbook written: {p}")
