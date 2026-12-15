#!/usr/bin/env python3
"""
Acceptance tests for Workstream 2 (preflight-extraction), pointed at the
synthetic "Whitfield" case (tests/fixtures/synthetic/). Regenerate the fixture
first if these fail unexpectedly:

    python3 tests/fixtures/synthetic/generate_synthetic_case.py

Covers, against case.DELIBERATE_GAPS:
  1. kycnote's XML parser reads a plain openpyxl-written workbook (see
     test_kycnote_xlsx_parser.py for the isolated unit test; here it's
     exercised end-to-end via the real Whitfield Fact Finder).
  2. inscalc/scripts/extract_ff_inputs.py captures the investment property
     loan (FF row 77) into other_debts — case.DELIBERATE_GAPS["missing_investment_loan"].
  3. inscalc/scripts/extract_results.py's F-08 hard-stop fires (exit 2) on the
     deliberately-stale needs calculator, naming the sentinel cell —
     case.DELIBERATE_GAPS["stale_workbook"].
  4. newsoatool preflight_client() surfaces the investment property debt,
     records all three liquid-savings figures + the one actually used, and
     FLAGs (does not silently pick) when KYC and the SME override disagree —
     case.DELIBERATE_GAPS["liquid_savings_conflict"].

Run: python3 tests/test_workstream2_preflight_extraction.py
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
FF_XLSX = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
CALC_XLSX = WHITFIELD / "Insurance Needs Calculator - Marcus Whitfield.xlsx"

_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}


def _run(cmd):
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", env=_ENV)


def _whitfield_copy_with_inscalc(dest_parent):
    """A temp copy of Whitfield with a dummy inscalc results JSON added — this test
    exercises preflight_client()'s debt/liquid-savings logic, which is unrelated to
    the "no inscalc JSON -> refuse" gate (see test_workstream6_preflight_gate.py).
    The real Whitfield fixture is deliberately left without one (case.py's needs
    calculator is intentionally stale — soa-compliance-check's B4 test relies on that
    gap), so this test works on a disposable copy instead of adding one permanently.

    Also neutralises the OTHER hard-refuse gate (Workstream 6b): Whitfield's own
    fixture now deliberately models a manual Insurance Inputs "Other debts" cell
    that disagrees with the Fact Finder's own debt sum (case.DELIBERATE_GAPS
    ["manual_other_debts_excludes_investment_loan"]) — exercised by
    test_workstream6_debt_refuse_gate.py, not this file — so it's cleared here too."""
    work_folder = Path(dest_parent) / "whitfield"
    shutil.copytree(WHITFIELD, work_folder)
    brightly_dir = work_folder / "Brightly"
    brightly_dir.mkdir(exist_ok=True)
    (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
        json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
    ff_inputs_path = brightly_dir / "Marcus Whitfield_ff_inputs.json"
    if ff_inputs_path.exists():
        snapshot = json.loads(ff_inputs_path.read_text(encoding="utf-8"))
        snapshot.get("inputs", {})["manual_other_debts_cell"] = None
        ff_inputs_path.write_text(json.dumps(snapshot), encoding="utf-8")
    return work_folder


def test_investment_property_debt_captured(failures):
    with tempfile.TemporaryDirectory() as tmp:
        os.environ["TEMP_OVERRIDE_UNUSED"] = ""  # no-op; extract_ff_inputs writes to /tmp/inscalc_temp
        r = _run([sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"),
                  str(FF_XLSX), "ws2_accept_test"])
        if r.returncode != 0:
            failures.append(f"extract_ff_inputs.py failed: {r.stderr}")
            return
        out_json = Path("/tmp/inscalc_temp/ws2_accept_test_ff_inputs.json")
        if not out_json.exists():
            failures.append("extract_ff_inputs.py did not write the expected output json")
            return
        inputs = json.loads(out_json.read_text(encoding="utf-8"))["inputs"]
        if inputs.get("investment_property_debt") != 410000.0:
            failures.append(f"investment_property_debt: expected 410000.0, got {inputs.get('investment_property_debt')!r}")
        if inputs.get("other_debts") != 410000.0:
            failures.append(f"other_debts: expected 410000.0 (just the investment property loan; "
                             f"personal loans are $0 in this case), got {inputs.get('other_debts')!r}")


def test_f08_hard_stop_names_stale_cell(failures):
    with tempfile.TemporaryDirectory() as tmp:
        out_json = Path(tmp) / "results.json"
        r = _run([sys.executable, str(REPO_ROOT / "inscalc" / "scripts" / "extract_results.py"),
                  str(CALC_XLSX), str(out_json)])
        if r.returncode != 2:
            failures.append(f"expected exit code 2 (hard stop) for the stale Whitfield calculator, got {r.returncode}")
        if "Life Insurance!B4" not in r.stderr or "Income Protection!B5" not in r.stderr:
            failures.append(f"expected the sentinel cells to be named in stderr; got: {r.stderr!r}")
        if "STOP: refusing to fall back to the Appendix A" not in r.stderr:
            failures.append("expected the existing F-08 refusal message; got something else — "
                             "check the hard-stop wasn't accidentally duplicated/replaced")


def test_preflight_debt_and_liquid_savings(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    with tempfile.TemporaryDirectory() as tmp:
        report = soatool.preflight_client(str(_whitfield_copy_with_inscalc(tmp)))

    debts = report["resolved"].get("debts_on_record", {})
    if debts.get("Investment property loan") != "$410,000":
        failures.append(f"debts_on_record missing/wrong investment property loan: {debts!r}")

    # As of Workstream 3, inscalc lands its inputs snapshot into the client folder
    # (tests/fixtures/synthetic/build_needs_calculator.py passes --client-folder), so
    # preflight can verify the investment property loan reached the calculator instead
    # of just flagging it for manual confirmation — see test_workstream3_entity_model.py
    # for the explicit end-to-end verification assertion.
    di_text = " ".join(report["data_issues"])
    if any(f.get("id") in ("debt_mismatch", "investment_property_debt_unverified")
           for f in report.get("flags", [])):
        failures.append(f"expected the investment property loan to verify cleanly against "
                         f"inscalc's landed inputs snapshot, but got a debt flag: {report.get('flags')!r}")

    liq = report["resolved"].get("liquid_savings")
    if liq is None:
        failures.append("expected resolved.liquid_savings to be recorded")
    else:
        if liq.get("fact_finder_cell") != "Yes":
            failures.append(f"fact_finder_cell: expected 'Yes' (the real-world non-numeric quirk), got {liq.get('fact_finder_cell')!r}")
        if liq.get("kyc_stated") != 30000.0:
            failures.append(f"kyc_stated: expected 30000.0, got {liq.get('kyc_stated')!r}")
        if liq.get("sme_override") != 65000.0:
            failures.append(f"sme_override: expected 65000.0, got {liq.get('sme_override')!r}")
        if liq.get("used_by_calculator") != 65000.0:
            failures.append(f"used_by_calculator: expected 65000.0 (the SME override wins), got {liq.get('used_by_calculator')!r}")
        if liq.get("source") != "sme_override":
            failures.append(f"source: expected 'sme_override', got {liq.get('source')!r}")

    if "Liquid savings conflict" not in di_text:
        failures.append("expected a data_issue FLAGging the KYC-vs-SME-override liquid savings conflict")

    if report.get("ready_to_generate") is not False:
        failures.append("expected ready_to_generate=False given the outstanding data_issues")


def main():
    if not FF_XLSX.exists() or not CALC_XLSX.exists():
        print(f"FAIL: fixtures not found under {WHITFIELD} — run "
              f"tests/fixtures/synthetic/generate_synthetic_case.py first.", file=sys.stderr)
        return 1

    failures = []
    test_investment_property_debt_captured(failures)
    test_f08_hard_stop_names_stale_cell(failures)
    test_preflight_debt_and_liquid_savings(failures)

    if failures:
        print("FAIL: Workstream 2 acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 2 (preflight-extraction) acceptance tests, all 3 checks")
    return 0


if __name__ == "__main__":
    sys.exit(main())
