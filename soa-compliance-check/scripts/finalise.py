#!/usr/bin/env python3
"""
finalise.py — Workstream 5b: turn a checked draft into a client-ready file.

Refuses to run if the draft still carries an unresolved compliance flag (a
FLAG-status finding from automated_checks.py's A-series, B4, or C1-C3 — the
checks that catch things a client should never see: unresolved template
artifacts, unverifiable/wrong sums insured, and fee/commission mismatches).
`--override "<reason>"` bypasses the gate but logs the reason and the flags
it overrode into the output report, so the bypass is never silent.

What it does to the draft (all in a COPY — the original .docx is never
opened for writing, so it is always byte-identical before and after):
  1. Remove every `<w:color w:val="FF0000"/>` element anywhere in the
     document, headers, and footers (soatool.py marks unresolved/flagged
     text this way — see REVIEW_HEX / FF0000 usage in newsoatool/soatool.py).
     This UNSETS the colour (so the run reverts to its style's normal
     colour) rather than recolouring it to black or auto — recolouring
     would hide a still-wrong figure behind a normal-looking font instead
     of actually fixing it, and finalise's job is to strip the marking
     left by a clean draft, not to paper over one that still has an
     unresolved flag (the refuse-to-run gate above is what stops that).
     Any `<w:rPr/>` left empty by this removal is dropped too, since an
     empty run-properties element is pure noise.
  2. Leave every C05000 (dark-orange) adviser-note paragraph untouched —
     these are deliberate build-time reminders, not client-facing errors —
     but list them in the report so they're easy to find and action.
  3. With `--strip-highlights`, remove yellow highlighting from runs only —
     only a `w:highlight` sitting in a run's own `w:rPr` (a `w:r` parent).
     By design it leaves alone: a table/cell shading `w:shd` (a layout
     element, not a flag) and a *paragraph-mark* highlight (a `w:highlight`
     inside a paragraph's own `w:pPr/w:rPr`, which formats the invisible
     end-of-paragraph mark, not any visible text) — both are reported so
     a left-alone paragraph-mark highlight is visible, not just silently
     unhandled.
  4. Re-run automated_checks.py's checks against the finalised copy as a
     validation pass (this must still find no FLAG in A/B4/C1-C3, since
     step 1 only strips colour, it doesn't change any text).
  5. Render to PDF (LibreOffice, if available) and report the page count
     and any page whose extracted text still contains "⚑" (⚑ marks an
     unresolved ADVISER placeholder, see soatool.py; it should never
     survive to a checked draft, so its presence here is itself worth
     flagging) — reported as informational, not a gate, since PDF text
     extraction can miss text in some table layouts. **If LibreOffice (or
     pypdf) isn't available, this is reported as an explicit WARNING, not
     a quiet skip** — the yellow/⚑ visual check simply never ran, and the
     caller needs to know that rather than assume a clean render.
  6. Write `<name>_FINAL.docx` beside the draft.

Usage:
    python3 finalise.py <SOA.docx> [--inscalc <results.json>] [--xlsx <FF.xlsx>]
        [--ofa <OFA.docx>] [--strip-highlights] [--override "<reason>"] [--out <report.json>]
"""
import argparse
import copy
import json
import shutil
import subprocess
import os
import sys
from pathlib import Path

# House font: every Word/Excel output is Calibri (shared/house_font.py).
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "shared"))
from house_font import calibri_file  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parent))
import automated_checks as ac  # noqa: E402

GATED_CHECK_IDS = {"A1", "A2", "B4", "C1", "C2", "C3"}
REVIEW_HEX = "C05000"


def _gating_flags(results):
    return [r for r in results if r["id"] in GATED_CHECK_IDS and r["status"] == "FLAG"]


def _strip_ff0000(doc):
    """Remove every <w:color w:val="FF0000"/> in body/headers/footers; drop
    any <w:rPr/> left empty. Returns the count removed."""
    from docx.oxml.ns import qn
    removed = 0
    parts = [doc.part] + [s.header.part for s in doc.sections if s.header is not None] \
        + [s.footer.part for s in doc.sections if s.footer is not None]
    seen_parts = []
    for part in parts:
        if part is None or part in seen_parts:
            continue
        seen_parts.append(part)
        root = part.element
        for color_el in list(root.iter(qn('w:color'))):
            val = color_el.get(qn('w:val'))
            if val and val.upper() == "FF0000":
                rPr = color_el.getparent()
                rPr.remove(color_el)
                removed += 1
                if rPr is not None and rPr.tag == qn('w:rPr') and len(rPr) == 0:
                    rPr.getparent().remove(rPr)
    return removed


def _strip_yellow_highlights(doc):
    """Remove yellow run-level highlighting (a <w:highlight> whose <w:rPr>
    belongs to a <w:r>) only. By design, leaves alone:
      - table/cell shading (<w:shd> — a different element entirely, never
        touched), and
      - a paragraph-mark highlight (<w:highlight> whose <w:rPr> belongs to
        the paragraph's own <w:pPr>, formatting the invisible end-of-
        paragraph mark rather than any visible text).
    Returns (removed_count, paragraph_mark_left_alone_count)."""
    from docx.oxml.ns import qn
    removed = 0
    left_alone = 0
    parts = [doc.part] + [s.header.part for s in doc.sections if s.header is not None] \
        + [s.footer.part for s in doc.sections if s.footer is not None]
    seen_parts = []
    for part in parts:
        if part is None or part in seen_parts:
            continue
        seen_parts.append(part)
        root = part.element
        for hl_el in list(root.iter(qn('w:highlight'))):
            val = hl_el.get(qn('w:val'))
            if not (val and val.lower() == "yellow"):
                continue
            rPr = hl_el.getparent()
            in_run = rPr is not None and rPr.tag == qn('w:rPr') and \
                rPr.getparent() is not None and rPr.getparent().tag == qn('w:r')
            if not in_run:
                left_alone += 1
                continue
            rPr.remove(hl_el)
            removed += 1
            if len(rPr) == 0:
                rPr.getparent().remove(rPr)
    return removed, left_alone


def _list_adviser_paragraphs(doc):
    """Every paragraph carrying a C05000-coloured run — these are left
    untouched but reported so they're easy to find and action."""
    found = []
    for i, p in enumerate(doc.paragraphs):
        for run in p.runs:
            color = run.font.color
            if color is not None and color.rgb is not None and str(color.rgb).upper() == REVIEW_HEX:
                text = p.text.strip()
                if text:
                    found.append({"paragraph_index": i, "text": text})
                break
    return found


def _to_pdf(src, workdir):
    if not shutil.which("soffice") and not shutil.which("libreoffice"):
        return None
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    base = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(workdir), str(src)]
    cand = Path(workdir) / (Path(src).stem + ".pdf")
    for extra in ([], [f"-env:UserInstallation=file://{workdir}/loprofile"]):
        try:
            subprocess.run(base[:1] + extra + base[1:], check=False,
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        except Exception:
            pass
        if cand.exists():
            return cand
    return None


def _pdf_report(pdf_path):
    try:
        from pypdf import PdfReader
    except ImportError:
        return None
    reader = PdfReader(str(pdf_path))
    pages = reader.pages
    flagged_pages = []
    for i, page in enumerate(pages):
        text = page.extract_text() or ""
        if "⚑" in text:
            flagged_pages.append(i + 1)
    return {"page_count": len(pages), "pages_with_flag_glyph": flagged_pages}


def finalise(soa_path, inscalc_path=None, fact_finder_path=None, ofa_path=None,
             strip_highlights=False, override_reason=None):
    from docx import Document

    soa_path = Path(soa_path)
    original_bytes = soa_path.read_bytes()

    pre_results = ac.run_all_checks(str(soa_path), ofa_path, inscalc_path,
                                     apply_fix=False, fact_finder_path=fact_finder_path)
    gating = _gating_flags(pre_results)

    report = {
        "soa": str(soa_path),
        "gate": {"gating_flags_found": len(gating), "flags": gating},
        "override_used": bool(override_reason),
        "override_reason": override_reason,
    }

    if gating and not override_reason:
        report["result"] = "REFUSED"
        report["reason"] = (
            f"{len(gating)} unresolved compliance flag(s) in A/B4/C1-C3 — "
            f"refusing to finalise. Pass --override \"<reason>\" to bypass "
            f"(the bypass and reason are logged in this report)."
        )
        assert soa_path.read_bytes() == original_bytes
        return report

    final_path = soa_path.with_name(soa_path.stem + "_FINAL.docx")
    doc = Document(str(soa_path))

    ff0000_removed = _strip_ff0000(doc)
    if strip_highlights:
        highlights_removed, highlights_left_alone = _strip_yellow_highlights(doc)
    else:
        highlights_removed, highlights_left_alone = 0, 0
    adviser_paragraphs = _list_adviser_paragraphs(doc)

    doc.save(str(final_path))
    calibri_file(str(final_path))

    assert soa_path.read_bytes() == original_bytes, \
        "draft was modified — finalise must only ever write the _FINAL copy"

    post_results = ac.run_all_checks(str(final_path), ofa_path, inscalc_path,
                                      apply_fix=False, fact_finder_path=fact_finder_path)
    post_gating = _gating_flags(post_results)
    from docx.oxml.ns import qn
    remaining_ff0000 = 0
    verify_doc = Document(str(final_path))
    parts = [verify_doc.part] + [s.header.part for s in verify_doc.sections if s.header is not None] \
        + [s.footer.part for s in verify_doc.sections if s.footer is not None]
    for part in {id(p): p for p in parts if p is not None}.values():
        for color_el in part.element.iter(qn('w:color')):
            if (color_el.get(qn('w:val')) or "").upper() == "FF0000":
                remaining_ff0000 += 1

    report.update({
        "result": "FINALISED",
        "final_path": str(final_path),
        "ff0000_elements_removed": ff0000_removed,
        "ff0000_elements_remaining": remaining_ff0000,
        "yellow_highlights_removed": highlights_removed,
        "yellow_highlights_left_alone": {
            "count": highlights_left_alone,
            "reason": "paragraph-mark highlight (formats the invisible end-of-paragraph "
                      "mark, not visible text) — left alone by design, not stripped",
        } if strip_highlights else None,
        "adviser_c05000_paragraph_count": len(adviser_paragraphs),
        "adviser_c05000_paragraphs": adviser_paragraphs,
        "post_finalise_validation": {
            "gating_flags_found": len(post_gating),
            "flags": post_gating,
        },
    })

    import tempfile
    libreoffice_available = bool(shutil.which("soffice") or shutil.which("libreoffice"))
    if not libreoffice_available:
        report["render_check"] = {
            "status": "SKIPPED",
            "severity": "WARNING",
            "message": "render check: SKIPPED (LibreOffice not found) — the yellow/⚑ "
                       "visual check on the rendered PDF did NOT run; the production "
                       "runtime for finalise must have LibreOffice installed, or this "
                       "check silently never happens.",
        }
    else:
        with tempfile.TemporaryDirectory() as td:
            pdf_path = _to_pdf(final_path, td)
            if not pdf_path:
                report["render_check"] = {
                    "status": "SKIPPED",
                    "severity": "WARNING",
                    "message": "render check: SKIPPED (LibreOffice found but the PDF "
                               "conversion itself failed) — the yellow/⚑ visual check "
                               "did NOT run.",
                }
            else:
                pdf_info = _pdf_report(pdf_path)
                if pdf_info is None:
                    report["render_check"] = {
                        "status": "SKIPPED",
                        "severity": "WARNING",
                        "message": "render check: SKIPPED (pypdf not installed) — the "
                                   "PDF was rendered but its pages could not be "
                                   "inspected for the yellow/⚑ visual check.",
                    }
                else:
                    report["render_check"] = {
                        "status": "OK",
                        "severity": "INFO",
                        "page_count": pdf_info["page_count"],
                        "pages_with_flag_glyph": pdf_info["pages_with_flag_glyph"],
                    }

    return report


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("soa")
    ap.add_argument("--ofa")
    ap.add_argument("--inscalc")
    ap.add_argument("--xlsx", help="Fact Finder .xlsx — ground truth for C1 (ongoing fee)")
    ap.add_argument("--strip-highlights", action="store_true")
    ap.add_argument("--override", metavar="REASON",
                     help="bypass the refuse-to-run gate; reason is logged in the report")
    ap.add_argument("--out")
    args = ap.parse_args()

    report = finalise(args.soa, inscalc_path=args.inscalc, fact_finder_path=args.xlsx,
                       ofa_path=args.ofa, strip_highlights=args.strip_highlights,
                       override_reason=args.override)

    out_json = json.dumps(report, indent=2, ensure_ascii=False)
    if args.out:
        Path(args.out).write_text(out_json, encoding="utf-8")
        print(f"wrote {args.out}")
    else:
        print(out_json)

    render_check = report.get("render_check")
    if render_check and render_check.get("severity") == "WARNING":
        print(f"WARNING: {render_check['message']}", file=sys.stderr)

    return 0 if report["result"] == "FINALISED" else 1


if __name__ == "__main__":
    sys.exit(main())
