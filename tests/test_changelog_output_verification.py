#!/usr/bin/env python3
"""
Acceptance tests for changelog.py's output-verification check (2026-09-09) —
found while diagnosing a real client (Blake Brookfield) whose client-fee-comparison
changelog entry claimed two fresh outputs (the .docx and .xlsx), logged
"completed", but the .xlsx on disk was actually 95 minutes OLDER than the run
that supposedly just produced it — a stale leftover from an earlier attempt.
A plain "does the file exist" check wouldn't have caught this (the stale file
is real, with real bytes); append_entry() now also checks each output's mtime
against the entry's own timestamp and flags anything implausibly old, without
ever blocking the append itself (logging the discrepancy beats refusing to log
at all).

Run: python3 tests/test_changelog_output_verification.py
"""
import datetime
import json
import os
import sys
import tempfile
import time
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "client-fee-comparison" / "scripts"))


def _base_entry(outputs):
    return {
        "skill": "client-fee-comparison",
        "trigger": "run fee table for Test Client",
        "status": "completed",
        "outputs": outputs,
    }


def test_fresh_output_is_not_flagged(failures):
    import changelog as cl
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = os.path.join(tmp, "client")
        os.makedirs(client_folder)
        out_path = os.path.join(client_folder, "Fee Comparison - Test.xlsx")
        with open(out_path, "w") as f:
            f.write("fresh bytes")

        entry = cl.append_entry(client_folder, _base_entry([out_path]))
        flags = [f for f in entry["flags"] if f["field"] == "output_verification"]
        if flags:
            failures.append(f"expected a genuinely fresh output to pass "
                             f"verification cleanly, got flags: {flags!r}")


def test_stale_output_is_flagged_reproducing_gemma_turner(failures):
    """The exact real-world shape: an output file that exists and has real
    content, but was last modified well before this changelog entry."""
    import changelog as cl
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = os.path.join(tmp, "client")
        os.makedirs(client_folder)
        stale_path = os.path.join(client_folder, "Fee Comparison - Test.xlsx")
        with open(stale_path, "w") as f:
            f.write("stale bytes from an earlier attempt")
        # Back-date the file's mtime by 95 minutes, matching the real incident.
        old_time = time.time() - 95 * 60
        os.utime(stale_path, (old_time, old_time))

        entry = cl.append_entry(client_folder, _base_entry([stale_path]))
        flags = [f for f in entry["flags"] if f["field"] == "output_verification"]
        if not flags:
            failures.append("expected a stale (95-minute-old) output to be "
                             "flagged, got no output_verification flag at all")
        elif "95 min" not in flags[0]["issue"] and "94 min" not in flags[0]["issue"]:
            failures.append(f"expected the flag to name roughly the real "
                             f"staleness, got: {flags[0]['issue']!r}")


def test_missing_output_is_flagged(failures):
    import changelog as cl
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = os.path.join(tmp, "client")
        os.makedirs(client_folder)
        missing_path = os.path.join(client_folder, "never_written.xlsx")

        entry = cl.append_entry(client_folder, _base_entry([missing_path]))
        flags = [f for f in entry["flags"] if f["field"] == "output_verification"]
        if not flags:
            failures.append("expected a missing output file to be flagged")
        elif "does not exist" not in flags[0]["issue"]:
            failures.append(f"expected a clear 'does not exist' message, got: "
                             f"{flags[0]['issue']!r}")


def test_verification_never_blocks_the_append(failures):
    """However bad the output situation looks, the entry must still be
    written — the whole point is to make the discrepancy visible in the audit
    trail, not to make the audit trail itself unreliable by refusing to log."""
    import changelog as cl
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = os.path.join(tmp, "client")
        os.makedirs(client_folder)
        try:
            cl.append_entry(client_folder, _base_entry(["/nonexistent/path.xlsx"]))
        except Exception as e:
            failures.append(f"expected append_entry to never raise over a bad "
                             f"output, got {type(e).__name__}: {e}")
            return
        entries = cl.read_entries(client_folder)
        if len(entries) != 1:
            failures.append(f"expected the entry to actually be written despite "
                             f"the verification failure, got {len(entries)} entries")


def test_non_completed_status_is_not_checked(failures):
    """A 'failed'/'partial'/'stopped' run isn't claiming its outputs are
    current — don't flag those."""
    import changelog as cl
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = os.path.join(tmp, "client")
        os.makedirs(client_folder)
        entry = _base_entry(["/nonexistent/path.xlsx"])
        entry["status"] = "failed"
        result = cl.append_entry(client_folder, entry)
        flags = [f for f in result["flags"] if f["field"] == "output_verification"]
        if flags:
            failures.append(f"expected no output_verification check on a "
                             f"non-completed run, got: {flags!r}")


def test_non_path_outputs_are_ignored(failures):
    """An 'output' that isn't an absolute filesystem path (e.g. a bare
    filename, a URL) shouldn't be treated as a missing file."""
    import changelog as cl
    with tempfile.TemporaryDirectory() as tmp:
        client_folder = os.path.join(tmp, "client")
        os.makedirs(client_folder)
        entry = cl.append_entry(client_folder, _base_entry(["not_a_real_path.txt"]))
        flags = [f for f in entry["flags"] if f["field"] == "output_verification"]
        if flags:
            failures.append(f"expected a non-absolute 'output' to be skipped "
                             f"rather than flagged as missing, got: {flags!r}")


def main():
    failures = []
    test_fresh_output_is_not_flagged(failures)
    test_stale_output_is_flagged_reproducing_gemma_turner(failures)
    test_missing_output_is_flagged(failures)
    test_verification_never_blocks_the_append(failures)
    test_non_completed_status_is_not_checked(failures)
    test_non_path_outputs_are_ignored(failures)

    if failures:
        print("FAIL: changelog output-verification acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: changelog output-verification acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
