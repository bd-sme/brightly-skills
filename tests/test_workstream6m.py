#!/usr/bin/env python3
"""
Acceptance test for Workstream 6m (2026-09-04) — port the Workstream 6l OneDrive
hydration fix to the legacy soatool/soatool.py (requested "just in case", since
this repo's trigger could still land there instead of newsoatool).

Mirrors test_workstream6l.py's checks against soatool/soatool.py instead of
newsoatool/soatool.py.

Run: python3 tests/test_workstream6m.py
"""
import sys
import zipfile
import tempfile
import os
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_convert_doc_to_bytes_calls_ensure_hydrated(failures):
    sys.path.insert(0, str(REPO_ROOT / "soatool"))
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "quote.docx")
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
            failures.append(f"expected soatool._convert_doc_to_bytes to call "
                             f"ensure_hydrated on {path!r}, got calls: {calls!r}")


def test_prepare_file_for_read_never_raises_when_hydration_unavailable(failures):
    sys.path.insert(0, str(REPO_ROOT / "soatool"))
    import soatool

    with mock.patch.object(soatool, "_wait_for_stable_file", lambda *a, **k: None):
        with mock.patch.dict(sys.modules, {"onedrive_hydrate": None}):
            try:
                soatool._prepare_file_for_read("/nonexistent/path.docx")
            except Exception as e:
                failures.append(f"expected _prepare_file_for_read to never raise, "
                                 f"got {type(e).__name__}: {e}")


def test_kyc_and_ff_reads_call_prepare_file_for_read(failures):
    src = (REPO_ROOT / "soatool" / "soatool.py").read_text(encoding="utf-8")
    idx_kyc = src.find('print("Reading KYC File Note...", flush=True)')
    idx_ff = src.find('print("Reading Fact Finder...", flush=True)')
    if idx_kyc == -1 or idx_ff == -1:
        failures.append("could not locate the KYC/Fact Finder read blocks")
        return
    if "_prepare_file_for_read(" not in src[idx_kyc:idx_kyc + 150]:
        failures.append("KYC File Note read doesn't call _prepare_file_for_read()")
    if "_prepare_file_for_read(" not in src[idx_ff:idx_ff + 150]:
        failures.append("Fact Finder read doesn't call _prepare_file_for_read()")


def main():
    failures = []
    test_convert_doc_to_bytes_calls_ensure_hydrated(failures)
    test_prepare_file_for_read_never_raises_when_hydration_unavailable(failures)
    test_kyc_and_ff_reads_call_prepare_file_for_read(failures)

    if failures:
        print("FAIL: Workstream 6m acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6m acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
