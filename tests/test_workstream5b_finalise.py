#!/usr/bin/env python3
"""
Acceptance tests for Workstream 5b (soa-compliance-check finalise), pointed at
the synthetic Whitfield case. Regenerate the fixture first if these fail
unexpectedly:

    python3 tests/fixtures/synthetic/generate_synthetic_case.py

Covers:
  1. The refuse-to-run gate: finalise refuses (does not write a _FINAL file)
     when the draft still carries an A/B4/C1-C3 FLAG, and reports which
     flags triggered the refusal.
  2. --override bypasses the gate, logs the reason, and produces a _FINAL
     file with zero `FF0000` colour elements remaining in its XML, a
     reported (and non-empty, on Whitfield) count of preserved C05000
     adviser paragraphs, and a re-validation pass whose gating-flag set is
     unchanged from the pre-finalise run (finalise only strips colour
     markup — it must never change, add, or silently drop a flag).
  3. The original draft file is byte-identical before and after finalise
     runs (proves finalise truly never writes to the draft — only to the
     separate _FINAL copy).

Run: python3 tests/test_workstream5b_finalise.py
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
import finalise as fin  # noqa: E402


def _latest(pattern):
    candidates = sorted(OUTPUT_DIR.glob(pattern), key=lambda p: p.stat().st_mtime)
    return candidates[-1] if candidates else None


def _ff0000_count(docx_path):
    import zipfile
    with zipfile.ZipFile(docx_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return xml.count("FF0000")


def test_refuses_without_override(failures):
    soa_path = _latest("SOA_Draft_*.docx")
    if not soa_path:
        failures.append("Whitfield SOA draft not found — run "
                         "tests/fixtures/synthetic/generate_synthetic_case.py first")
        return None

    with tempfile.TemporaryDirectory() as tmp:
        work_copy = Path(tmp) / soa_path.name
        shutil.copy(soa_path, work_copy)
        report = fin.finalise(str(work_copy), fact_finder_path=str(FF_XLSX))

        if report["result"] != "REFUSED":
            failures.append(f"expected finalise to REFUSE a draft with known gating "
                             f"flags (no --override); got: {report['result']!r}")
        if report["gate"]["gating_flags_found"] < 1:
            failures.append("expected at least one gating flag reported in the refusal")
        final_path = work_copy.with_name(work_copy.stem + "_FINAL.docx")
        if final_path.exists():
            failures.append("finalise must not write a _FINAL file when it refuses to run")


def test_override_finalises_and_preserves_draft(failures):
    soa_path = _latest("SOA_Draft_*.docx")
    if not soa_path:
        failures.append("Whitfield SOA draft not found")
        return

    original_bytes = soa_path.read_bytes()

    pre_results = None
    try:
        import automated_checks as ac
        pre_results = ac.run_all_checks(str(soa_path), fact_finder_path=str(FF_XLSX))
    except Exception as exc:  # pragma: no cover
        failures.append(f"could not compute pre-finalise checks for comparison: {exc!r}")

    report = fin.finalise(str(soa_path), fact_finder_path=str(FF_XLSX),
                           strip_highlights=True,
                           override_reason="acceptance test — Whitfield's gating flags "
                                            "are the documented deliberate fixture gaps")

    # Draft byte-identical before and after, regardless of outcome.
    after_bytes = soa_path.read_bytes()
    if after_bytes != original_bytes:
        failures.append("the original draft was modified by finalise — it must only "
                         "ever write the separate _FINAL copy")

    if report["result"] != "FINALISED":
        failures.append(f"expected FINALISED with --override, got: {report!r}")
        return

    final_path = Path(report["final_path"])
    try:
        if not final_path.exists():
            failures.append(f"_FINAL file was not written: {final_path}")
            return

        # Zero FF0000 in the output XML.
        remaining = _ff0000_count(final_path)
        if remaining != 0:
            failures.append(f"expected zero 'FF0000' occurrences in the finalised XML, "
                             f"found {remaining}")
        if report["ff0000_elements_remaining"] != 0:
            failures.append(f"finalise's own report claims "
                             f"{report['ff0000_elements_remaining']} FF0000 elements "
                             f"remain — should be 0")
        if report["ff0000_elements_removed"] < 1:
            failures.append("expected at least one FF0000 element to have been removed "
                             "(Whitfield's draft has several unresolved-code markers)")

        # Adviser (C05000) flag count reported.
        if "adviser_c05000_paragraph_count" not in report:
            failures.append("report is missing adviser_c05000_paragraph_count")
        elif report["adviser_c05000_paragraph_count"] < 1:
            failures.append("expected at least one C05000 adviser paragraph reported "
                             "on Whitfield's draft (it has known template-gap notes)")

        # --strip-highlights was passed: the report must say what was removed AND
        # what was deliberately left alone (paragraph-mark highlights), not silently
        # skip mentioning the latter.
        left_alone = report.get("yellow_highlights_left_alone")
        if left_alone is None:
            failures.append("expected yellow_highlights_left_alone to be reported "
                             "when --strip-highlights is used")
        elif "count" not in left_alone or "reason" not in left_alone:
            failures.append(f"yellow_highlights_left_alone is missing count/reason: "
                             f"{left_alone!r}")

        # The render check must never be a quiet skip — when LibreOffice/pypdf isn't
        # available it must show up as an explicit WARNING, not just be absent.
        render_check = report.get("render_check")
        if render_check is None:
            failures.append("report is missing render_check entirely")
        elif render_check["status"] == "SKIPPED" and render_check.get("severity") != "WARNING":
            failures.append(f"a SKIPPED render_check must carry severity WARNING, "
                             f"not silently skip: {render_check!r}")
        elif render_check["status"] not in ("OK", "SKIPPED"):
            failures.append(f"unexpected render_check status: {render_check!r}")

        # Re-validation ran and reports the SAME gating-flag count as pre-finalise —
        # finalise strips colour only, so it must not add, remove, or hide a flag.
        post = report.get("post_finalise_validation")
        if post is None:
            failures.append("report is missing post_finalise_validation")
        elif pre_results is not None:
            pre_gating = [r for r in pre_results if r["id"] in fin.GATED_CHECK_IDS
                          and r["status"] == "FLAG"]
            if post["gating_flags_found"] != len(pre_gating):
                failures.append(f"post-finalise gating-flag count changed: "
                                 f"pre={len(pre_gating)} post={post['gating_flags_found']} "
                                 f"— finalise must not alter check outcomes")
    finally:
        if final_path.exists():
            final_path.unlink()


def main():
    failures = []
    test_refuses_without_override(failures)
    test_override_finalises_and_preserves_draft(failures)

    if failures:
        print("FAIL: Workstream 5b (finalise) acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 5b (soa-compliance-check finalise) acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
