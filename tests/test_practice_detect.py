#!/usr/bin/env python3
"""House rule (CLAUDE.md): pick the practice from the client notes; ask when unsure.

Run: python3 tests/test_practice_detect.py   (or pytest)
"""
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))
import practice as P  # noqa: E402

CASES = [
    ("Prosperum client - annual review due", "prosperum"),
    ("Adviser: Scott Brouwer. Wants to retire at 60.", "prosperum"),
    ("David Jennings to present the ROA", "prosperum"),
    ("Brightday Australia new client from the FWA", "brightday"),
    ("Meeting with Tom Strmecki on Tuesday", "brightday"),
    ("Thomas Strmecki is the adviser", "brightday"),
    ("Client wants to consolidate super", None),                       # neither -> ask
    ("Referred by Prosperum to Brightday Australia", None),             # both -> ask
    ("", None),
    ("prosperumwealth.com.au portal", None),                            # whole words only
]


def test_detect(failures):
    for text, want in CASES:
        got = P.detect(text)
        if got != want:
            failures.append(f"detect({text!r}) = {got!r}, expected {want!r}")


def test_every_practice_has_triggers(failures):
    for name, rec in P._all().items():
        if not rec.get("detect"):
            failures.append(f"practice {name!r} has no 'detect' words in shared/practices.json")


def main():
    failures = []
    test_detect(failures)
    test_every_practice_has_triggers(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
