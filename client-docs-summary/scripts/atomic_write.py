#!/usr/bin/env python3
"""
atomic_write.py — write bytes into a OneDrive-synced folder without ever exposing
a partially-written file, and without leaving the file exposed to the write-then-
immediate-read-back OneDrive deadlock (2026-09-04, Workstream 6n).

Two distinct problems, both from writing straight into a synced tree:

1. A naive `doc.save(out_path)` / `wb.save(out_path)` truncates-then-streams —
   OneDrive can start uploading a partial multi-MB document mid-write. Fixed the
   same way newsoatool/soatool.py's _atomic_write_bytes() already does it: stage
   the finished bytes to a local temp file, copy once into the destination
   directory as a `.part`, then os.replace() over the target (atomic rename on
   the same filesystem).

2. Even with that fix, the instant a file lands via os.replace() into a synced
   folder, the OneDrive File Provider extension can briefly deadlock (OSError
   errno 11 — EDEADLK, "Resource deadlock avoided") on the very next open() of
   that same path. This bit a real production run: Brightly's own post-generation
   step (copying a just-written Fee Comparison .docx elsewhere for a Teams
   attachment) hit exactly this, moments after client-fee-comparison wrote it
   with a bare wb.save()/doc.save() and no staging at all. Requesting hydration
   right after the write (macOS `brctl download`) narrows that window. It cannot
   eliminate the race (the deadlock is a kernel/provider timing issue outside our
   control) — callers reading this file back should still retry-on-EDEADLK, per
   the OneDrive deadlock workaround documented in kycnote/SKILL.md.
"""
import os
import sys
import tempfile
import shutil


def atomic_write_bytes(data, dest):
    """Write `data` (bytes) to `dest` atomically, then nudge OneDrive to hydrate it.

    Never raises for the nudge step (best-effort only); the write itself can
    still raise (a genuinely full disk, a permissions error, etc.) — that's a
    real failure the caller should see.
    """
    # A client folder without its Brightly/ subfolder yet is normal on a first run.
    os.makedirs(os.path.dirname(os.path.abspath(dest)), exist_ok=True)
    fd, staged = tempfile.mkstemp(suffix=".tmp", dir=tempfile.gettempdir())
    part = dest + ".part"
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        shutil.copy2(staged, part)
        os.replace(part, dest)
    finally:
        for leftover in (staged, part):
            try:
                os.unlink(leftover)
            except OSError:
                pass

    if sys.platform == "darwin":
        try:
            import subprocess
            subprocess.run(["brctl", "download", dest], check=False,
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                            timeout=5)
        except Exception:
            pass
