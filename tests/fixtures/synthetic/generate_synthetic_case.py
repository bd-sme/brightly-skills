#!/usr/bin/env python3
"""
Single entry point: generates the complete "Whitfield" synthetic regression case —
Fact Finder, KYC File Note, Insurance Needs Calculator (+ ff_inputs/results JSON),
insurance summary, fee comparison workbook, and a full SOA draft + OFA (via the real
newsoatool.process_soa() engine) — all derived from case.py so figures reconcile by
construction except the deliberate gaps (see case.DELIBERATE_GAPS).

Usage:
    python3 tests/fixtures/synthetic/generate_synthetic_case.py [output_dir]

Runs the denylist check on every file it writes before finishing — refuses to leave
a real-client term in the output directory.
"""
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO_ROOT = HERE.parents[2]
sys.path.insert(0, str(HERE))

import build_fact_finder
import build_kyc_note
import build_needs_calculator
import build_insurance_summary
import build_fee_workbook
import build_omnilife_quote
import build_soa_and_ofa


def main(out_dir):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    written = []

    ff = build_fact_finder.build(out_dir / "Fact_Finder_Whitfield.xlsx")
    written.append(ff)
    print(f"[1/7] Fact Finder      -> {ff}")

    kyc = build_kyc_note.build(out_dir)
    written.append(kyc)
    print(f"[2/7] KYC File Note    -> {kyc}")

    calc, ff_inputs = build_needs_calculator.build(ff, out_dir)
    written += [calc, ff_inputs]
    print(f"[3/7] Needs calculator -> {calc}")

    ins = build_insurance_summary.build(
        out_dir / "TAL Existing Cover Summary - Marcus Whitfield.docx")
    written.append(ins)
    print(f"[4/7] Insurance summary-> {ins}")

    fee = build_fee_workbook.build(out_dir)
    written.append(fee)
    print(f"[5/7] Fee workbook     -> {fee}")

    quote = build_omnilife_quote.build(
        out_dir / "Insurance Summary - Marcus Whitfield.docx")
    written.append(quote)
    print(f"[6/7] OMNILife quote   -> {quote}")

    soa_ofa = build_soa_and_ofa.build(out_dir)
    written += [soa_ofa["soa_path"], soa_ofa["ofa_path"]]
    print(f"[7/7] SOA + OFA draft  -> {soa_ofa['soa_path']}, {soa_ofa['ofa_path']}")

    print("\nRunning denylist check over every generated file...")
    result = subprocess.run(
        [sys.executable, str(REPO_ROOT / "tests" / "scripts" / "check_denylist.py"), *map(str, written)],
    )
    if result.returncode != 0:
        print("\nFAILED — a generated fixture contains a real-client term. See above.", file=sys.stderr)
        sys.exit(1)
    print("\nAll fixtures generated and denylist-clean.")


if __name__ == "__main__":
    dest = sys.argv[1] if len(sys.argv) > 1 else str(HERE / "whitfield")
    main(dest)
