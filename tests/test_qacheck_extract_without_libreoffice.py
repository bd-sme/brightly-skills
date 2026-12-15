#!/usr/bin/env python3
"""
Regression test (2026-10-26): the soa-compliance-check skill must work in a
paraplanner's own Claude (Windows PC, LibreOffice not on PATH, no pandoc), not
only on Brightly.

Before this fix, extract_advice_doc.py on such a machine extracted NO SoA text
at all, yet its automatic scan still printed "none found" — reading as a clean
result when nothing had been checked. Now:
  - docx_text() reads the Word text directly (python-docx) as a fallback;
  - the scan says SKIPPED when there is genuinely no text;
  - LibreOffice is also looked for in its standard install folders.

Run: python3 tests/test_qacheck_extract_without_libreoffice.py
"""
import contextlib
import io
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "soa-compliance-check" / "scripts"))
import extract_advice_doc as e  # noqa: E402

SOA = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "Brightly" / \
    "SOA_Draft_Marcus_Whitfield_20260902.docx"


def test_docx_text_fallback_reads_the_document(failures):
    text = e.docx_text(str(SOA))
    if "Marcus Whitfield" not in text or "Fees, Charges, Commissions" not in text:
        failures.append("docx_text() did not return the SoA's body text")
    if "$" not in text:
        failures.append("docx_text() lost table/body money figures")


def test_scan_says_skipped_when_no_text(failures):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        e.scan([], [], [])
    out = buf.getvalue()
    if "SKIPPED" not in out or "none found" in out:
        failures.append(f"empty scan must say SKIPPED, not 'none found': {out!r}")


def test_whole_run_without_libreoffice_or_pandoc(failures, tmp_path=None):
    import tempfile
    real_find, real_which = e.find_soffice, e.which
    e.find_soffice = lambda: None
    e.which = lambda *names: None            # no pandoc / pdftotext either
    try:
        with tempfile.TemporaryDirectory() as td:
            prefix = str(Path(td) / "soa")
            argv, sys.argv = sys.argv, ["x", str(SOA), "--out", prefix]
            buf = io.StringIO()
            try:
                with contextlib.redirect_stdout(buf):
                    e.main()
            finally:
                sys.argv = argv
            out = buf.getvalue()
            pages = Path(prefix + ".pages.txt")
            if not pages.exists() or "Marcus Whitfield" not in pages.read_text(encoding="utf-8"):
                failures.append("no-LibreOffice run did not write the SoA text to .pages.txt")
            if not Path(prefix + ".md").exists():
                failures.append("no-pandoc run did not write the plain-text .md fallback")
            if "[3] Money figures" not in out or "SKIPPED" in out:
                failures.append("no-LibreOffice run should still scan the Word text")
    finally:
        e.find_soffice, e.which = real_find, real_which


def main():
    failures = []
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
