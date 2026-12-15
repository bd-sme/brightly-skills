#!/usr/bin/env python3
"""
Advice documents (2026-10-19): every SOA/ROA is set entirely in Calibri.

shared/house_font.py rewrites a saved package so every font is Calibri, drops the
theme references that would override it, and leaves bullet glyph fonts alone.

Run: python3 tests/test_house_font.py
"""
import io
import re
import sys
import tempfile
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))

import docx  # noqa: E402
import openpyxl  # noqa: E402
from openpyxl.styles import Font  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

from house_font import calibri_bytes, calibri_file  # noqa: E402


def _fonts(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    found, theme_refs = set(), 0
    for n in z.namelist():
        if not n.endswith(".xml") or n == "word/fontTable.xml":
            continue
        x = z.read(n).decode("utf-8", "ignore")
        found.update(re.findall(r'w:(?:ascii|hAnsi|cs|eastAsia)="([^"]+)"', x))
        found.update(re.findall(r'<a:latin typeface="([^"]+)"', x))
        found.update(re.findall(r'<name val="([^"]+)"', x))
        theme_refs += len(re.findall(r"w:asciiTheme=", x))
    return found, theme_refs


def _docx_bytes():
    d = docx.Document()
    p = d.add_paragraph()
    r = p.add_run("Arial text")
    r.font.name = "Arial"
    r2 = p.add_run("Theme text")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:asciiTheme"), "minorHAnsi")
    rf.set(qn("w:hAnsiTheme"), "minorHAnsi")
    r2._r.get_or_add_rPr().append(rf)
    r3 = p.add_run("")
    r3.font.name = "Symbol"
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def _xlsx_bytes():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Arial cell"
    ws["A1"].font = Font(name="Arial", bold=True)
    ws["A2"] = "=1+1"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_docx(failures):
    out = calibri_bytes(_docx_bytes(), "x.docx")
    fonts, theme_refs = _fonts(out)
    if fonts - {"Calibri", "Symbol"}:
        failures.append(f"docx: non-Calibri fonts left: {sorted(fonts - {'Calibri', 'Symbol'})}")
    if "Symbol" not in fonts:
        failures.append("docx: the Symbol bullet font must be kept")
    if theme_refs:
        failures.append("docx: theme font references must be removed (they override Calibri)")
    texts = [p.text for p in docx.Document(io.BytesIO(out)).paragraphs]
    if "Arial textTheme text" not in texts:
        failures.append(f"docx: text changed: {texts!r}")


def test_xlsx(failures):
    out = calibri_bytes(_xlsx_bytes(), "x.xlsx")
    fonts, _ = _fonts(out)
    if fonts - {"Calibri"}:
        failures.append(f"xlsx: non-Calibri fonts left: {sorted(fonts - {'Calibri'})}")
    ws = openpyxl.load_workbook(io.BytesIO(out)).active
    if ws["A1"].value != "Arial cell" or not ws["A1"].font.bold or ws["A2"].value != "=1+1":
        failures.append("xlsx: content, bold or formula changed")


def test_passthrough(failures):
    if calibri_bytes(b"not a zip", "x.docx") != b"not a zip":
        failures.append("a corrupt package must be returned unchanged, never raise")
    if calibri_bytes(b"%PDF-1.4", "x.pdf") != b"%PDF-1.4":
        failures.append("non-Office files must be returned unchanged")


def test_save_paths(failures):
    with tempfile.TemporaryDirectory() as tmp:
        dest = Path(tmp) / "SOA.docx"
        dest.write_bytes(_docx_bytes())
        calibri_file(str(dest))
        fonts, _ = _fonts(dest.read_bytes())
        if fonts - {"Calibri", "Symbol"}:
            failures.append(f"calibri_file did not apply Calibri to a .docx: {sorted(fonts)}")
        dest2 = Path(tmp) / "book.xlsx"
        dest2.write_bytes(_xlsx_bytes())
        calibri_file(str(dest2))
        fonts, _ = _fonts(dest2.read_bytes())
        if fonts - {"Calibri"}:
            failures.append(f"calibri_file did not apply Calibri: {sorted(fonts)}")


def main():
    failures = []
    for t in (test_docx, test_xlsx, test_passthrough, test_save_paths):
        t(failures)
    if failures:
        print("FAIL: house font tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: house font tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
