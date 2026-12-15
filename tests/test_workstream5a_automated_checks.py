#!/usr/bin/env python3
"""
Acceptance tests for Workstream 5a (soa-compliance-check automated checks),
pointed at the synthetic Whitfield case. Regenerate the fixture first if these
fail unexpectedly:

    python3 tests/fixtures/synthetic/generate_synthetic_case.py

Covers:
  1. Injected defects: a malformed dollar figure ("$1,38,926"-style — wrong
     digit grouping of an amount that appears correctly elsewhere) is
     auto-FIXED by C7; a duplicated boilerplate contradiction is FLAGged by D1.
  2. The clean Whitfield draft: A1, C1, C3, C7 have no FLAG; B4 SKIPs (no
     inscalc results — a separate, already-documented gap, not a compliance
     failure); A1's one PASS-adjacent finding and A2's remaining findings are
     individually justified (see the assertions below) rather than silently
     ignored.

Run: python3 tests/test_workstream5a_automated_checks.py
"""
import shutil
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
CHECK_SCRIPTS_DIR = REPO_ROOT / "soa-compliance-check" / "scripts"
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
OUTPUT_DIR = WHITFIELD / "Brightly"
FF_XLSX = WHITFIELD / "Fact_Finder_Whitfield.xlsx"

sys.path.insert(0, str(CHECK_SCRIPTS_DIR))
import automated_checks as ac  # noqa: E402


def _latest(pattern):
    candidates = sorted(OUTPUT_DIR.glob(pattern), key=lambda p: p.stat().st_mtime)
    return candidates[-1] if candidates else None


def _by_id(results):
    out = {}
    for r in results:
        out.setdefault(r["id"], []).append(r)
    return out


def test_clean_draft(failures):
    soa_path = _latest("SOA_Draft_*.docx")
    ofa_path = _latest("OFA_Draft_*.docx")
    if not soa_path or not ofa_path:
        failures.append("Whitfield SOA/OFA draft not found — run "
                         "tests/fixtures/synthetic/generate_synthetic_case.py first")
        return

    results = ac.run_all_checks(str(soa_path), str(ofa_path), fact_finder_path=str(FF_XLSX))
    by_id = _by_id(results)

    # A1: exactly one FLAG, and it must be the documented, deliberate exception
    # (case.py's needs calculator is intentionally stale — see DELIBERATE_GAPS).
    a1_flags = [r for r in by_id.get("A1", []) if r["status"] == "FLAG"]
    if len(a1_flags) != 1 or "NeedsAnalysisTable" not in a1_flags[0]["message"]:
        failures.append(f"expected exactly one A1 flag (the documented NeedsAnalysisTable "
                         f"gap), got: {a1_flags!r}")

    # A2 — 2026-09-01 correction: root cause fixed (a fund with cover but no IP
    # component now reads "Nil"/"N/A" instead of a blank cell) — expect ZERO A2 flags.
    a2_flags = [r for r in by_id.get("A2", []) if r["status"] == "FLAG"]
    if a2_flags:
        failures.append(f"expected zero A2 flags on the clean draft, got: {a2_flags!r}")
    # The table-classification debug output must be present (2026-09-01 addition) —
    # one INFO entry per table, so a misfire on a real SOA is visible without
    # re-investigating from scratch.
    a2_info = [r for r in by_id.get("A2", []) if r["status"] == "INFO"]
    if not a2_info:
        failures.append("expected A2 to emit a table-classification INFO entry per table")

    # B4 — 2026-09-01 correction: Whitfield's draft DOES recommend sums insured (the
    # OMNILife quote fixture resolved them), but no inscalc results exist (deliberately
    # stale calculator) — this must FLAG "cannot verify", not silently SKIP. SKIP is
    # only correct when there's no insurance recommendation section at all.
    b4 = by_id.get("B4", [])
    b4_flags = [r for r in b4 if r["status"] == "FLAG"]
    if not b4_flags or "cannot verify sums insured" not in b4_flags[0]["message"]:
        failures.append(f"expected a B4 'cannot verify sums insured' FLAG (a recommendation "
                         f"section exists but no inscalc results were supplied): {b4!r}")
    if any(r["status"] == "SKIP" for r in b4):
        failures.append(f"B4 should not SKIP when an insurance recommendation section "
                         f"exists: {b4!r}")

    for cid in ("C1", "C3", "C7"):
        flags = [r for r in by_id.get(cid, []) if r["status"] == "FLAG"]
        if flags:
            failures.append(f"expected no {cid} flags on the clean draft: {flags!r}")


def test_injected_defects(failures):
    from docx import Document

    soa_path = _latest("SOA_Draft_*.docx")
    if not soa_path:
        failures.append("Whitfield SOA draft not found")
        return

    with tempfile.TemporaryDirectory() as tmp:
        injected_path = Path(tmp) / "injected.docx"
        shutil.copy(soa_path, injected_path)

        doc = Document(str(injected_path))

        # Inject a malformed dollar figure — same digit grouping error as the brief's
        # "$1,38,926" example — as a mis-typed duplicate of an amount that already
        # appears correctly elsewhere in the document (Life/TPD cover, $700,000, each
        # stated at least twice), so C7 has an unambiguous correction to make.
        target_correct = "$700,000"
        target_malformed = "$7,00,000"  # same digits (700000), wrong grouping
        replaced = False
        for p in doc.paragraphs:
            if target_correct in p.text and not replaced:
                ac._replace_text_in_runs(p, target_correct, target_malformed)
                replaced = True
                break
        if not replaced:
            for t in doc.tables:
                for row in t.rows:
                    for cell in row.cells:
                        if target_correct in cell.text:
                            ac._replace_text_in_runs(cell, target_correct, target_malformed)
                            replaced = True
                            break
                    if replaced:
                        break
                if replaced:
                    break
        if not replaced:
            failures.append(f"could not find {target_correct!r} anywhere to mis-type for "
                             f"the C7 test — fixture content may have changed")
            return

        # Inject a duplicated boilerplate contradiction: the trigger phrase AND its
        # contradicting sentence, both present.
        pair = ac.D1_PAIRS[0]
        new_p = doc.add_paragraph(pair["trigger"] + ". No performance fee applies to this "
                                                     "investment.")

        doc.save(str(injected_path))

        results = ac.run_all_checks(str(injected_path), fact_finder_path=str(FF_XLSX),
                                    apply_fix=True)
        by_id = _by_id(results)

        c7_fixed = [r for r in by_id.get("C7", []) if r["status"] == "FIXED"]
        if not c7_fixed:
            failures.append(f"expected a C7 FIXED finding for the injected malformed "
                             f"dollar figure; got: {by_id.get('C7', [])!r}")

        d1_flags = [r for r in by_id.get("D1", []) if r["status"] == "FLAG"]
        if not d1_flags:
            failures.append(f"expected a D1 FLAG for the injected boilerplate "
                             f"contradiction; got: {by_id.get('D1', [])!r}")

        # Confirm the fix was actually applied to the saved document (not just reported).
        fixed_doc = Document(str(injected_path))
        fixed_text = ac.full_text(fixed_doc)
        if target_malformed in fixed_text:
            failures.append(f"{target_malformed!r} still present after --fix — the "
                             f"correction was not actually written to the document")
        if target_correct not in fixed_text:
            failures.append(f"{target_correct!r} not found after the fix — expected the "
                             f"malformed figure to be corrected back to it")


def main():
    failures = []
    test_clean_draft(failures)
    test_injected_defects(failures)

    if failures:
        print("FAIL: Workstream 5a automated-checks acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 5a (soa-compliance-check automated checks) acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
