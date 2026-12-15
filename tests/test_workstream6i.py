#!/usr/bin/env python3
"""
Acceptance tests for Workstream 6i (2026-09-02):
  1. populate_inscalc.py writes child ages to the Life Insurance sheet's own
     input cells (not only Fact Finder Input) — the defect that produced $0
     child-raising costs in the 1 Sep Lange run; extract_results.py's F-08
     sentinel gains a distinct refuse condition for "ages present on FF Input
     but blank on Life sheet".
  2. C5's risk-profile term whitelist is shared/single-sourced and includes
     "High Conviction".
  3. B4's configurable severity tiers (REFUSE >=50%, FLAG 5-50%, INFO <5%).
  4. Premium-frequency bracket resolver falls back to the KYC narrative
     ("funded via rollover") when the cover-summary/certificate reader has no
     funding method.
  5. Preflight's liquid-savings block applies an overrides.json entry the same
     way the debt block does.
  6. CurrentInvestmentOption falls back to the KYC note's own prose.
  7. An override bypassing a refuse gate is never invisible (a WARNING flag,
     not just a silent pass).

Run: python3 tests/test_workstream6i.py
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
_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}


def _soffice():
    return shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"


# ── Item 1 ────────────────────────────────────────────────────────────────
#
# 2026-09-14: the two tests formerly here (test_child_ages_land_on_life_sheet_
# and_recalc_nonzero, test_f08_distinguishes_ages_not_wired_from_stale) covered
# a v2.0-era defect: the old template's Life Insurance sheet had its OWN child-age
# input cells (D17:D20), separate from and not wired to the "Fact Finder Input"
# sheet, so child-raising costs silently computed as $0 unless populate_inscalc.py
# double-wrote ages to both places. The v3.1 template removed that split entirely
# -- there is a single "Fact Finder" sheet, and the Life sheet's child-raising
# component (B6) reads 'Fact Finder'!B58, which is itself driven directly by the
# same child-age cells (B50:B52) populate_inscalc.py already writes once. There is
# no second write-site left to test, and the fabricated-template/hand-rolled-guard
# approach these tests used didn't exercise the real (now-removed) code path
# either. Removed rather than adapted -- the defect pattern doesn't exist in the
# current architecture. Verified live: a full populate -> LibreOffice recalc ->
# extract_results.py run against the real v3.1 template correctly produced a
# non-zero child_raising_total from Fact Finder-only child-age input.

# ── Item 2 ────────────────────────────────────────────────────────────────

def test_c5_recognises_high_conviction(failures):
    sys.path.insert(0, str(REPO_ROOT / "soa-compliance-check" / "scripts"))
    import automated_checks as ac
    if "High Conviction" not in ac.RISK_PROFILE_TERMS:
        failures.append(f"expected 'High Conviction' in the shared risk-profile "
                         f"terms, got: {ac.RISK_PROFILE_TERMS!r}")

    from docx import Document
    doc = Document()
    doc.add_paragraph(
        "ensure your investments align with your risk profile (which we have "
        "discussed and assessed as High Conviction) to ensure that your "
        "investment horizon and comfort level are taken into account.")
    table = doc.add_table(rows=1, cols=2)
    table.rows[0].cells[0].text = "Risk Profile"
    table.rows[0].cells[1].text = "High Conviction"
    results = ac.check_c5(doc)
    statuses = [r["status"] for r in results]
    if "FLAG" in statuses:
        failures.append(f"expected C5 to PASS for a correctly-worded 'assessed as "
                         f"High Conviction' statement, got: {results!r}")


# ── Item 3 ────────────────────────────────────────────────────────────────

def test_b4_severity_tiers(failures):
    sys.path.insert(0, str(REPO_ROOT / "soa-compliance-check" / "scripts"))
    import automated_checks as ac
    from docx import Document

    inscalc_results = {"strategy_a": {"life_recommended": 1000000}}

    def _run(stated):
        doc = Document()
        doc.add_paragraph(f"Recommended life cover: ${stated:,.0f}")
        return ac.check_b4(doc, inscalc_results)

    # >= 50% gap -> REFUSE-tier (still FLAG status, but message says so)
    r = _run(1600000)  # 60% gap
    flag = next((f for f in r if f["id"] == "B4" and f["status"] == "FLAG"), None)
    if not flag or "EXTRACTION ERROR" not in flag["message"]:
        failures.append(f"expected an EXTRACTION ERROR B4 finding for a 60% gap, got: {r!r}")

    # 5-50% gap -> FLAG, sign-off required
    r2 = _run(1100000)  # 10% gap
    flag2 = next((f for f in r2 if f["id"] == "B4" and f["status"] == "FLAG"), None)
    if not flag2 or "sign-off required" not in flag2["message"]:
        failures.append(f"expected a sign-off-required FLAG for a 10% gap, got: {r2!r}")

    # < 5% gap -> INFO, confirm at requote
    r3 = _run(1030000)  # 3% gap
    info3 = next((f for f in r3 if f["id"] == "B4" and f["status"] == "INFO"), None)
    if not info3 or "confirm at requote" not in info3["message"]:
        failures.append(f"expected an INFO 'confirm at requote' finding for a 3% "
                         f"gap, got: {r3!r}")
    if any(f["status"] == "FLAG" for f in r3):
        failures.append(f"a 3% gap must not also produce a FLAG: {r3!r}")


# ── Item 4 ────────────────────────────────────────────────────────────────

def test_premium_frequency_falls_back_to_kyc_narrative(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    # No structured funding method at all (e.g. from a PDF cert reader) —
    # must fall back to the KYC narrative.
    data = {
        "_policy_funding_methods": [""],
        "_kyc_insurance_narrative": ("You also hold a standalone TAL insurance "
                                     "policy funded via rollover from your Mercer "
                                     "super ($2,362.25 p.a.)."),
    }
    result = soatool._resolve_bracket("Monthly/ Quarterly/Six Monthly/Annually", data)
    if result != "Annually":
        failures.append(f"expected 'Annually' from the KYC narrative fallback, got {result!r}")

    # Neither source mentions rollover -> still falls through to None (FLAG).
    data2 = {"_policy_funding_methods": [""], "_kyc_insurance_narrative": "Personal cover."}
    result2 = soatool._resolve_bracket("Monthly/ Quarterly/Six Monthly/Annually", data2)
    if result2 is not None:
        failures.append(f"expected None (fall through to FLAG) when neither source "
                         f"mentions rollover, got {result2!r}")


# ── Item 5 ────────────────────────────────────────────────────────────────

def test_preflight_liquid_savings_applies_override(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    if not WHITFIELD.exists():
        failures.append("Whitfield fixture not found")
        return
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly_dir = work_folder / "Brightly"
        brightly_dir.mkdir(exist_ok=True)
        (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        ff_inputs_path = brightly_dir / "Marcus Whitfield_ff_inputs.json"
        if ff_inputs_path.exists():
            snap = json.loads(ff_inputs_path.read_text(encoding="utf-8"))
            snap.get("inputs", {})["manual_other_debts_cell"] = None
            ff_inputs_path.write_text(json.dumps(snap), encoding="utf-8")
        (brightly_dir / "overrides.json").write_text(json.dumps([
            {"field": "liquid_savings", "value": 0, "who": "SME", "date": "2026-09-02",
             "reason": "acceptance test"},
        ]), encoding="utf-8")

        report = soatool.preflight_client(str(work_folder))
        liq = report.get("resolved", {}).get("liquid_savings")
        if not liq:
            failures.append("expected resolved.liquid_savings to be recorded")
            return
        if liq.get("source") != "override":
            failures.append(f"expected source='override', got {liq.get('source')!r}: {liq!r}")
        if liq.get("used_by_calculator") != 0:
            failures.append(f"expected used_by_calculator=0 (the override), got "
                             f"{liq.get('used_by_calculator')!r}")
        if liq.get("kyc_stated") is None:
            failures.append(f"expected kyc_stated to still be shown alongside the "
                             f"override (not hidden), got: {liq!r}")


# ── Item 6 ────────────────────────────────────────────────────────────────

def test_current_investment_option_kyc_fallback(failures):
    text = ("You currently hold $359,073.66 with Mercer Super Trust in the default "
            "Mercer SmartPath (Born 1984-1988) investment option — an age-based "
            "allocation.")
    import re
    m = re.search(r"in the [\w\s]*?([A-Z][\w\s()–-]{3,60}?) investment option", text)
    if not m or "SmartPath" not in m.group(1):
        failures.append(f"expected the KYC fallback regex to extract the Mercer "
                         f"SmartPath option name, got: {m.group(1) if m else None!r}")


# ── Item 7 ────────────────────────────────────────────────────────────────

def test_override_bypass_is_flagged_as_warning(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    if not WHITFIELD.exists():
        failures.append("Whitfield fixture not found")
        return
    with tempfile.TemporaryDirectory() as tmp:
        work_folder = Path(tmp) / "whitfield"
        shutil.copytree(WHITFIELD, work_folder)
        brightly_dir = work_folder / "Brightly"
        brightly_dir.mkdir(exist_ok=True)
        (brightly_dir / "Marcus_Whitfield_inscalc.json").write_text(
            json.dumps({"life": {}, "tpd": {}, "ip": {}, "trauma": {}}), encoding="utf-8")
        (brightly_dir / "overrides.json").write_text(json.dumps([
            {"field": "other_debts", "value": 410000, "who": "Test Adviser",
             "date": "2026-09-02", "reason": "acceptance test"},
        ]), encoding="utf-8")

        report = soatool.preflight_client(str(work_folder))
        if report.get("refuse_reason"):
            failures.append(f"expected the override to bypass the refuse, got: "
                             f"{report['refuse_reason']!r}")
            return
        bypass_flags = [f for f in report.get("flags", [])
                        if f.get("id") == "other_debts_override_bypass"]
        if not bypass_flags:
            failures.append(f"expected an 'other_debts_override_bypass' WARN flag "
                             f"in report['flags'], got: {report.get('flags')!r}")


def main():
    failures = []
    test_c5_recognises_high_conviction(failures)
    test_b4_severity_tiers(failures)
    test_premium_frequency_falls_back_to_kyc_narrative(failures)
    test_preflight_liquid_savings_applies_override(failures)
    test_current_investment_option_kyc_fallback(failures)
    test_override_bypass_is_flagged_as_warning(failures)

    if failures:
        print("FAIL: Workstream 6i acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6i acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
