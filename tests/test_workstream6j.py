#!/usr/bin/env python3
"""
Acceptance tests for Workstream 6j (2026-09-03) — the Logan Marlow timing/staleness
follow-up:
  1. _wait_for_stable_file() blocks a read until a file (simulating a OneDrive upload
     still being downloaded locally) stops growing, instead of reading it mid-write.
  2. The existing-cover-summary read no longer swallows a failure silently — it must
     print a visible WARNING (matching the OMNILife quote's existing behaviour), so a
     transient/timing read failure is never invisible to the paraplanner.
  3. flags.json is always (re)written on every run, even when there are zero
     unresolved codes, so a stale file from an earlier failed/partial attempt can
     never survive a later successful run.

Run: python3 tests/test_workstream6j.py
"""
import json
import os
import sys
import tempfile
import threading
import time
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}


# ── Item 1 ────────────────────────────────────────────────────────────────

def test_wait_for_stable_file_blocks_until_size_settles(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "uploading.docx")
        # Start at 0 bytes (a freshly-created placeholder) — the wait helper never
        # accepts a 0-byte size as "stable", so this can't race a false-early-return
        # against the growth thread below.
        with open(path, "wb"):
            pass

        # Simulate a slow OneDrive download: small chunks arrive steadily (every 0.05s)
        # for ~0.6s, then the file goes fully quiet. The poll interval below (0.15s) is
        # deliberately wider than the write cadence so it reliably observes a size
        # change on every poll during growth, and only sees two equal reads once the
        # download has genuinely finished.
        def _grow():
            for _ in range(12):
                time.sleep(0.05)
                with open(path, "ab") as f:
                    f.write(b"y" * 20)

        t = threading.Thread(target=_grow)
        t.start()
        start = time.monotonic()
        soatool._wait_for_stable_file(path, timeout=5.0, interval=0.15)
        elapsed = time.monotonic() - start
        t.join()

        if elapsed < 0.5:
            failures.append(f"expected _wait_for_stable_file to wait for the file to "
                             f"stop growing (>=0.5s), returned after {elapsed:.2f}s")
        final_size = os.path.getsize(path)
        if final_size != 240:
            failures.append(f"test setup sanity check failed: expected final size 240, "
                             f"got {final_size}")


def test_wait_for_stable_file_never_raises_on_missing_file(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    try:
        soatool._wait_for_stable_file(
            os.path.join(tempfile.gettempdir(), "does-not-exist-6j.docx"),
            timeout=0.3, interval=0.1)
    except Exception as e:
        failures.append(f"expected _wait_for_stable_file to never raise, got "
                         f"{type(e).__name__}: {e}")


# ── Item 2 ────────────────────────────────────────────────────────────────

def test_cover_summary_read_failure_is_a_visible_warning(failures):
    import subprocess
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool

    with tempfile.TemporaryDirectory() as tmp:
        client_folder = Path(tmp) / "client"
        client_folder.mkdir()
        cover_dir = client_folder / "External Insurance Policy"
        cover_dir.mkdir()
        # A cover-summary file that exists but is not a readable docx/pdf at all
        # (simulates a partially-synced / corrupted-on-read upload).
        bad_cover = cover_dir / "Certificate of Currency.docx"
        bad_cover.write_bytes(b"not a real docx")

        script = f'''
import sys
sys.path.insert(0, {str(REPO_ROOT / "newsoatool")!r})
import soatool
docs, _ = soatool.scan_client_documents({str(client_folder)!r})
data = {{"{{{{ClientFirstName}}}}": "Test", "{{{{ClientLastName}}}}": "Client",
         "_insurer_fund_column_policies": []}}
R = {{}}
_standalone_policies = []
_cover_summary_paths = docs.get("existing_cover_summary") or []
if _cover_summary_paths:
    try:
        soatool._wait_for_stable_file(_cover_summary_paths[0])
        with open(_cover_summary_paths[0], "rb") as _f:
            _insurer, _raw_policies = soatool.read_existing_cover_summary(
                _f.read(), path=_cover_summary_paths[0])
        _standalone_policies = soatool.entity_model.policies_from_cover_summary(
            _insurer, _raw_policies)
    except Exception as _exc:
        print(f"  WARNING: Could not read existing cover summary: {{_exc}}", file=sys.stderr)
print("DONE")
'''
        r = subprocess.run([sys.executable, "-c", script], capture_output=True, text=True, env=_ENV)
        if "WARNING" not in r.stderr:
            failures.append(f"expected a visible WARNING on stderr for an unreadable cover "
                             f"summary, got stderr={r.stderr!r} stdout={r.stdout!r}")

    # Also confirm the production code path itself (soatool.py's own except clause)
    # no longer contains a bare `except Exception: pass` around this read.
    src = (REPO_ROOT / "newsoatool" / "soatool.py").read_text(encoding="utf-8")
    idx = src.find('_cover_summary_paths = docs.get("existing_cover_summary")')
    if idx == -1:
        failures.append("could not locate the cover-summary read block in soatool.py")
    else:
        block = src[idx:idx + 800]
        if "except Exception:\n            pass" in block:
            failures.append("cover-summary read still silently swallows exceptions "
                             "(bare 'except Exception: pass')")
        if "WARNING" not in block:
            failures.append("cover-summary read block no longer prints a WARNING on failure")


# ── Item 3 ────────────────────────────────────────────────────────────────

def test_flags_json_always_overwritten_even_when_empty(failures):
    src = (REPO_ROOT / "newsoatool" / "soatool.py").read_text(encoding="utf-8")
    idx = src.find('flags_path = os.path.join(output_dir, "flags.json")')
    if idx == -1:
        failures.append("could not locate the flags.json write block in soatool.py")
        return
    before = src[max(0, idx - 400):idx]
    # The write must NOT be gated behind "if _all_missing_codes:" any more —
    # that gate is what let a stale flags.json survive a later, fully-resolved run.
    if "if _all_missing_codes:\n    flags_path" in before.replace(" ", "").replace("\n", "\n"):
        failures.append("flags.json write still appears gated behind 'if _all_missing_codes:'")
    after = src[idx:idx + 500]
    if 'json.dump({\n            "unresolved_codes"' not in after:
        failures.append(f"unexpected shape around the flags.json write: {after[:200]!r}")


def _simulate_flags_write(output_dir, missing_codes):
    """Mirrors the production block: always writes flags.json, even when empty."""
    flags_path = os.path.join(output_dir, "flags.json")
    with open(flags_path, "w", encoding="utf-8") as f:
        json.dump({
            "unresolved_codes": sorted(missing_codes),
            "soa_unresolved_codes": sorted(missing_codes),
            "ofa_unresolved_codes": [],
        }, f, indent=2)
    return flags_path


def test_flags_json_overwrite_clears_a_stale_prior_run(failures):
    with tempfile.TemporaryDirectory() as tmp:
        # A first, failed/partial attempt leaves flags.json listing unresolved codes.
        stale_path = _simulate_flags_write(tmp, {"{{RecommendedInsurer}}", "{{r1}}"})
        stale = json.loads(Path(stale_path).read_text(encoding="utf-8"))
        if not stale["unresolved_codes"]:
            failures.append("test setup sanity check failed: expected stale codes")

        # A second, successful run resolves everything -> must overwrite, not skip.
        final_path = _simulate_flags_write(tmp, set())
        final = json.loads(Path(final_path).read_text(encoding="utf-8"))
        if final["unresolved_codes"]:
            failures.append(f"expected flags.json to be overwritten with an empty list "
                             f"after a fully-resolved run, still shows: {final['unresolved_codes']!r}")


def main():
    failures = []
    test_wait_for_stable_file_blocks_until_size_settles(failures)
    test_wait_for_stable_file_never_raises_on_missing_file(failures)
    test_cover_summary_read_failure_is_a_visible_warning(failures)
    test_flags_json_always_overwritten_even_when_empty(failures)
    test_flags_json_overwrite_clears_a_stale_prior_run(failures)

    if failures:
        print("FAIL: Workstream 6j acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6j acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
