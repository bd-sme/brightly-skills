#!/usr/bin/env python3
"""
Acceptance test for Workstream 6l (2026-09-04) — the Quinn Pembury EDEADLK
incident: "the insurance quote is stuck in OneDrive sync (EDEADLK) ... you'll
need to fill that ... directly in the doc."

Root cause: newsoatool/soatool.py hydrates a OneDrive cloud-only file
(onedrive_hydrate.ensure_hydrated()) ONLY for paths supplied explicitly via
config (kyc_note, fact_finder, insurance_quote, ...), in a loop near the start of
_run_generate(). The OMNILife insurance quote and the existing-cover-summary
document are near-always AUTO-DISCOVERED inside this script instead (via
_find_insurance_quote() / scan_client_documents()) — exactly Charlotte's case
("quote is in the folder", no explicit path) — so they never reached that loop.
The only guard actually wired into their read path was Workstream 6j's
_wait_for_stable_file(), which only polls file SIZE. A OneDrive placeholder that
hasn't started downloading at all reports its correct, final size immediately —
it looks "stable" right away — but reading its bytes then raises OSError
(EDEADLK), exactly as Brightly reported.

Fix: a new _prepare_file_for_read() helper (waits for size stability, THEN
forces hydration via onedrive_hydrate.ensure_hydrated()) is now called at every
read site — not just config-supplied ones — including inside
_convert_doc_to_bytes() (used by both OMNILife-quote read call sites) and both
existing-cover-summary read sites.

Run: python3 tests/test_workstream6l.py
"""
import os
import sys
import tempfile
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_convert_doc_to_bytes_calls_ensure_hydrated(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "quote.docx")
        # A minimal, valid .docx (a zip) so the ".docx direct read" branch runs.
        import zipfile
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr("word/document.xml", "<root/>")

        calls = []

        def _fake_ensure_hydrated(p, min_bytes=1):
            calls.append(p)
            return True

        with mock.patch.object(soatool, "_wait_for_stable_file", lambda *a, **k: None):
            fake_module = mock.MagicMock()
            fake_module.ensure_hydrated = _fake_ensure_hydrated
            with mock.patch.dict(sys.modules, {"onedrive_hydrate": fake_module}):
                soatool._convert_doc_to_bytes(path)

        if path not in calls:
            failures.append(f"expected _convert_doc_to_bytes to call ensure_hydrated "
                             f"on {path!r} (an auto-discovered document's read path), "
                             f"got calls: {calls!r}")


def test_prepare_file_for_read_calls_both_guards(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    calls = []
    with mock.patch.object(soatool, "_wait_for_stable_file",
                            lambda p, **k: calls.append(("stable", p))):
        fake_module = mock.MagicMock()
        fake_module.ensure_hydrated = lambda p, min_bytes=1: calls.append(("hydrate", p)) or True
        with mock.patch.dict(sys.modules, {"onedrive_hydrate": fake_module}):
            soatool._prepare_file_for_read("/some/path.docx")

    kinds = [c[0] for c in calls]
    if kinds != ["stable", "hydrate"]:
        failures.append(f"expected _prepare_file_for_read to call the stability "
                         f"wait THEN hydration, in that order, got: {kinds!r}")


def test_prepare_file_for_read_never_raises_when_hydration_unavailable(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    with mock.patch.object(soatool, "_wait_for_stable_file", lambda *a, **k: None):
        with mock.patch.dict(sys.modules, {"onedrive_hydrate": None}):
            try:
                soatool._prepare_file_for_read("/nonexistent/path.docx")
            except Exception as e:
                failures.append(f"expected _prepare_file_for_read to never raise even "
                                 f"if onedrive_hydrate is unimportable, got "
                                 f"{type(e).__name__}: {e}")


def test_cover_summary_read_sites_use_prepare_file_for_read(failures):
    src = (REPO_ROOT / "newsoatool" / "soatool.py").read_text(encoding="utf-8")
    # Both existing-cover-summary read blocks must call the combined helper, not
    # the size-only stability wait alone (that was the exact gap in this incident).
    idx1 = src.find('_cover_summary_paths = docs.get("existing_cover_summary")')
    idx2 = src.find('_cover_paths = _cur_docs.get("existing_cover_summary")')
    if idx1 == -1 or idx2 == -1:
        failures.append("could not locate both existing-cover-summary read blocks")
        return
    block1 = src[idx1:idx1 + 300]
    block2 = src[idx2:idx2 + 300]
    if "_prepare_file_for_read(" not in block1:
        failures.append("first existing-cover-summary read block doesn't call "
                         "_prepare_file_for_read() — a cold OneDrive placeholder "
                         "there will still raise unguarded EDEADLK")
    if "_prepare_file_for_read(" not in block2:
        failures.append("second existing-cover-summary read block (CurrentInsurer "
                         "resolution) doesn't call _prepare_file_for_read()")


def main():
    failures = []
    test_convert_doc_to_bytes_calls_ensure_hydrated(failures)
    test_prepare_file_for_read_calls_both_guards(failures)
    test_prepare_file_for_read_never_raises_when_hydration_unavailable(failures)
    test_cover_summary_read_sites_use_prepare_file_for_read(failures)

    if failures:
        print("FAIL: Workstream 6l acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6l acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
