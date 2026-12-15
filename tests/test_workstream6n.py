#!/usr/bin/env python3
"""
Acceptance test for Workstream 6n (2026-09-04) — the confirmed write-side
EDEADLK finding (real traceback from Brightly, a real client run):

    OSError: [Errno 11] Resource deadlock avoided:
      '.../a real client's/Brightly/Fee Comparison - Parker Oakley Stanwick.docx'

raised from a `shutil.copy2()` copying a Fee Comparison .docx that
client-fee-comparison had *just* written with a bare `doc.save(out_path)` /
`wb.save(out_path)` straight into the OneDrive-synced folder — no atomic
staging at all (unlike newsoatool's _atomic_write_bytes(), added for F-04).
That's two compounding gaps:

  1. F-04 (partial-write exposure) was never actually fixed for
     client-fee-comparison specifically, despite being marked done in
     REMEDIATION_2026-08-24.md (it only ever covered newsoatool/model_assets.py).
  2. Even a properly-staged write can hit the OneDrive File Provider deadlock on
     the very next open() of that path — a real, confirmed production failure,
     not a hypothesis.

Fix: shared/atomic_write.py (atomic_write_bytes) — stage-then-replace, plus a
best-effort macOS `brctl download` nudge right after the write to narrow the
race window for whatever reads the file back next. Wired into both
client-fee-comparison writers. Both newsoatool/SKILL.md and
client-fee-comparison/SKILL.md now also document the read-back-side retry
(mirroring kycnote's existing, working "OneDrive deadlock workaround"), since
the deadlock itself happens in Brightly's own post-generation tooling, which
this repo cannot patch directly.

Run: python3 tests/test_workstream6n.py
"""
import os
import sys
import tempfile
from pathlib import Path
from unittest import mock

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_atomic_write_bytes_writes_correct_content(failures):
    sys.path.insert(0, str(REPO_ROOT / "shared"))
    import atomic_write

    with tempfile.TemporaryDirectory() as tmp:
        dest = os.path.join(tmp, "Fee Comparison - Test Client.docx")
        payload = b"fake docx bytes " * 100
        with mock.patch("subprocess.run") as _run:  # no real brctl on this box
            atomic_write.atomic_write_bytes(payload, dest)
        if not os.path.exists(dest):
            failures.append("atomic_write_bytes did not create the destination file")
            return
        with open(dest, "rb") as f:
            got = f.read()
        if got != payload:
            failures.append("atomic_write_bytes wrote the wrong content")
        # No leftover staging artifacts.
        leftovers = [p for p in os.listdir(tmp) if p != os.path.basename(dest)]
        if leftovers:
            failures.append(f"atomic_write_bytes left stray files behind: {leftovers!r}")


def test_atomic_write_bytes_nudges_on_darwin_only(failures):
    sys.path.insert(0, str(REPO_ROOT / "shared"))
    import atomic_write

    with tempfile.TemporaryDirectory() as tmp:
        dest = os.path.join(tmp, "out.docx")
        with mock.patch.object(atomic_write.sys, "platform", "darwin"):
            with mock.patch("subprocess.run") as _run:
                atomic_write.atomic_write_bytes(b"x", dest)
                if not _run.called:
                    failures.append("expected a brctl nudge attempt on darwin")
                elif _run.call_args[0][0][:2] != ["brctl", "download"]:
                    failures.append(f"expected 'brctl download <path>', got: "
                                     f"{_run.call_args[0][0]!r}")

        with tempfile.TemporaryDirectory() as tmp2:
            dest2 = os.path.join(tmp2, "out.docx")
            with mock.patch.object(atomic_write.sys, "platform", "win32"):
                with mock.patch("subprocess.run") as _run2:
                    atomic_write.atomic_write_bytes(b"x", dest2)
                    if _run2.called:
                        failures.append("did not expect a brctl nudge attempt on win32")


def test_atomic_write_bytes_never_raises_if_nudge_fails(failures):
    sys.path.insert(0, str(REPO_ROOT / "shared"))
    import atomic_write

    with tempfile.TemporaryDirectory() as tmp:
        dest = os.path.join(tmp, "out.docx")
        with mock.patch.object(atomic_write.sys, "platform", "darwin"):
            with mock.patch("subprocess.run", side_effect=FileNotFoundError("no brctl")):
                try:
                    atomic_write.atomic_write_bytes(b"x", dest)
                except Exception as e:
                    failures.append(f"expected the nudge failure to be swallowed, got "
                                     f"{type(e).__name__}: {e}")
        if not os.path.exists(dest):
            failures.append("the write itself should still have succeeded")


def test_fee_comparison_writers_use_atomic_write(failures):
    for fname in ("build_comparison_doc.py", "build_workbook.py"):
        src = (REPO_ROOT / "client-fee-comparison" / "scripts" / fname).read_text(encoding="utf-8")
        if "from atomic_write import atomic_write_bytes" not in src:
            failures.append(f"{fname} doesn't import atomic_write_bytes")
        if "atomic_write_bytes(" not in src:
            failures.append(f"{fname} doesn't call atomic_write_bytes()")
        # The old bare-save-straight-into-OneDrive call must be gone.
        if "doc.save(out_path)" in src or "wb.save(out_path)" in src:
            failures.append(f"{fname} still has a bare .save(out_path) call — "
                             f"the exact pattern that produced the confirmed "
                             f"a real client EDEADLK")


def test_skill_docs_mention_write_side_deadlock_retry(failures):
    for skill_md in ("newsoatool/SKILL.md", "client-fee-comparison/SKILL.md"):
        text = (REPO_ROOT / skill_md).read_text(encoding="utf-8")
        if "Errno 11" not in text and "EDEADLK" not in text:
            failures.append(f"{skill_md} doesn't document the write-side OneDrive "
                             f"deadlock retry")


def main():
    failures = []
    test_atomic_write_bytes_writes_correct_content(failures)
    test_atomic_write_bytes_nudges_on_darwin_only(failures)
    test_atomic_write_bytes_never_raises_if_nudge_fails(failures)
    test_fee_comparison_writers_use_atomic_write(failures)
    test_skill_docs_mention_write_side_deadlock_retry(failures)

    if failures:
        print("FAIL: Workstream 6n acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6n acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
