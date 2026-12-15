#!/usr/bin/env python3
"""
OneDrive "Files On-Demand" hydration helper (macOS/OpenClaw + Windows).

OneDrive keeps files as cloud-only placeholders: they appear in directory
listings (so `glob`/`ls` find them) but their bytes are NOT on local disk.
Headless reads — PyMuPDF (`fitz.open`), python-docx, python-calamine, plain
`open()` — then get a stub, block, or raise `OSError` (commonly EDEADLK,
"Resource deadlock avoided"). The result is silent degradation (a template
default image survives) or a run that dies mid-read.

This module forces a file's bytes fully local BEFORE a script reads it, and
verifies the result, so callers can distinguish "cloud-only, sync pending"
from "genuinely missing". It never raises — callers decide how to degrade.

The approach mirrors the documented kycnote workaround: read the file through
to trigger the OneDrive file provider to materialise it; if the provider is
wedged, nudge it by opening the containing folder (macOS) and retry.
"""
import os
import sys
import time
import subprocess


def _read_through(path):
    """Read the whole file to force OneDrive to hydrate it.

    Returns the number of bytes read (full size once local). Raises OSError if
    the placeholder cannot be materialised (e.g. EDEADLK while the provider is
    downloading or wedged).
    """
    total = 0
    with open(path, "rb") as f:
        while True:
            chunk = f.read(1 << 20)   # 1 MiB
            if not chunk:
                break
            total += len(chunk)
    return total


def _nudge(path):
    """macOS: ask the file provider to materialise the file, preferring a HEADLESS
    request over launching Finder. `brctl download` requests hydration for a path with
    no GUI; only if that is unavailable/fails do we fall back to opening the containing
    folder (which also nudges the OneDrive provider). No-op off macOS; on Windows the
    read-through in _read_through is enough."""
    if sys.platform != "darwin":
        return
    # Preferred: headless hydration request, no Finder window.
    try:
        r = subprocess.run(["brctl", "download", path], check=False,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        if r.returncode == 0:
            return
    except Exception:
        pass
    # Fallback: opening the containing folder in Finder nudges the provider to hydrate.
    folder = path if os.path.isdir(path) else os.path.dirname(path)
    if not folder:
        return
    try:
        subprocess.run(["open", folder], check=False,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass


def ensure_hydrated(path, *, min_bytes=1, attempts=6, wait=5.0, verbose=True):
    """Best-effort force a OneDrive cloud-only file fully local before reading.

    Returns True if the file exists and is readable with at least `min_bytes`
    bytes; False if it could not be hydrated after `attempts` tries. Never
    raises.
    """
    if not path or not os.path.exists(path):
        return False
    last = None
    for i in range(attempts):
        try:
            n = _read_through(path)
            if n >= min_bytes:
                return True
            last = "read 0 bytes (placeholder)"
        except OSError as e:
            last = e
        if verbose:
            print(f"  hydrate: {os.path.basename(path)} not local yet "
                  f"(attempt {i + 1}/{attempts}: {last}); nudging OneDrive…",
                  flush=True)
        _nudge(path)
        time.sleep(wait)
    if verbose:
        print(f"  hydrate: FAILED to bring {os.path.basename(path)} local after "
              f"{attempts} attempts ({last}) — likely cloud-only (OneDrive sync "
              f"pending).", flush=True)
    return False


def hydrate_all(paths, *, min_bytes=1, verbose=True):
    """Hydrate several input files. Returns a dict {path: bool}. Skips falsy
    entries and paths that don't exist (those are 'missing', not 'cloud-only')."""
    out = {}
    for p in paths:
        if not p:
            continue
        out[p] = ensure_hydrated(p, min_bytes=min_bytes, verbose=verbose)
    return out


if __name__ == "__main__":
    for arg in sys.argv[1:]:
        print(f"{arg}: {'hydrated' if ensure_hydrated(arg) else 'FAILED (cloud-only?)'}")
