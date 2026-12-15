#!/usr/bin/env python3
"""
Fails (exit 1) if any staged file's content contains a term from tests/denylist.py.

Usage:
    python3 tests/scripts/check_denylist.py                 # scan git-staged files
    python3 tests/scripts/check_denylist.py --all            # scan every tracked file
    python3 tests/scripts/check_denylist.py path1 path2 ...  # scan specific files

Installed as a pre-commit hook by tests/scripts/install_hooks.sh. Matches are
case-insensitive on a word boundary (so a denylisted "Kim" doesn't match inside
"Kimberley"). Docx/xlsx files are decompressed and scanned as their actual XML text
(not raw compressed bytes — see _extract_zip_text) so a real name could still be
caught inside a Word/Excel document, without the short-term false positives a raw
binary scan produces on compressed noise.

tests/denylist.py itself, and this file's own __pycache__ bytecode, are excluded —
the denylist file legitimately contains every term by definition.
"""
import re
import subprocess
import sys
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "tests"))
import hashlib  # noqa: E402

from denylist import ALL_DENYLIST_HASHES, MAX_WORDS, SALT  # noqa: E402

_WORD = re.compile(r"\w+")


def _digest(phrase):
    return hashlib.sha256((SALT + phrase).encode()).hexdigest()


def _hits(text):
    """Every 1..MAX_WORDS word run whose salted hash is on the denylist.

    Word-boundary semantics as before (a term never matches inside a longer word),
    punctuation between words ignored, case-insensitive."""
    words = [w.lower() for w in _WORD.findall(text)]
    found = []
    for n in range(1, MAX_WORDS + 1):
        for i in range(len(words) - n + 1):
            phrase = " ".join(words[i:i + n])
            if _digest(phrase) in ALL_DENYLIST_HASHES:
                found.append(phrase)
    return found


def _git_staged_files():
    out = subprocess.run(
        ["git", "diff", "--cached", "--name-only", "--diff-filter=ACM"],
        cwd=REPO_ROOT, capture_output=True, text=True, check=True,
    ).stdout
    return [REPO_ROOT / p for p in out.splitlines() if p.strip()]


def _git_all_tracked_files():
    out = subprocess.run(
        ["git", "ls-files"], cwd=REPO_ROOT, capture_output=True, text=True, check=True,
    ).stdout
    return [REPO_ROOT / p for p in out.splitlines() if p.strip()]


def _extract_zip_text(path):
    """docx/xlsx/pptx are ZIP archives — the readable content lives in compressed
    XML members. Scanning the raw outer file bytes for a short term is worse than
    useless: DEFLATE compression means genuine text almost never survives as a
    literal byte substring, while short terms (3-4 letters) have a real chance of
    a coincidental match in compressed binary noise — a guaranteed false-positive
    generator. Decompress and concatenate every .xml/.rels member instead."""
    parts = []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            try:
                parts.append(z.read(name).decode("utf-8", errors="ignore"))
            except Exception:
                continue
    return "\n".join(parts)


def scan_file(path):
    """Return a list of (term, offset) hits, or [] if clean / unreadable."""
    try:
        data = path.read_bytes()
    except (FileNotFoundError, PermissionError, IsADirectoryError):
        return []

    try:
        text = _extract_zip_text(path)
    except zipfile.BadZipFile:
        # Not a zip-based format — best-effort plain-text decode (covers .md/.py/
        # .json/.txt and legacy binary formats where literal text can still occur).
        text = data.decode("utf-8", errors="ignore")
        if not text.strip():
            text = data.decode("latin-1", errors="ignore")
    except Exception:
        return []

    return [(term, 0) for term in dict.fromkeys(_hits(text))]


def main():
    args = sys.argv[1:]
    if args and args[0] == "--hash":
        # Print the hash to paste into tests/denylist.py — the term itself is never stored.
        print(_digest(" ".join(w.lower() for w in _WORD.findall(" ".join(args[1:])))))
        return 0
    if args and args[0] == "--all":
        files = _git_all_tracked_files()
    elif args:
        files = [Path(a) for a in args]
    else:
        files = _git_staged_files()

    denylist_path = (REPO_ROOT / "tests" / "denylist.py").resolve()

    violations = []
    for f in files:
        if not f.exists() or f.is_dir():
            continue
        if "__pycache__" in f.parts:
            continue
        if f.resolve() == denylist_path:
            continue
        hits = scan_file(f)
        if hits:
            violations.append((f, hits))

    if not violations:
        print(f"denylist check: clean ({len(files)} file(s) scanned)")
        return 0

    print("ERROR: real-client denylist terms found in staged files:", file=sys.stderr)
    for f, hits in violations:
        rel = f.relative_to(REPO_ROOT) if f.is_relative_to(REPO_ROOT) else f
        terms = ", ".join(t for t, _ in hits)
        print(f"  {rel}: {terms}", file=sys.stderr)
    print(
        "\nA real client's name or identifier (tests/denylist.py) is present in a "
        "file about to be committed. If this is a synthetic fixture, rename the "
        "entity to something unrelated — never a close variant of the real name.",
        file=sys.stderr,
    )
    return 1


if __name__ == "__main__":
    sys.exit(main())
