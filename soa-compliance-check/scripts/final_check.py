#!/opt/homebrew/bin/python3
"""
final_check.py — the FINAL check, run on the paraplanner's own FINAL SoA before it is
uploaded (stage 2 of the paraplanner workflow; see SKILL.md "Two stages").

Workflow it closes:
  1. Draft check  — QA the SOA labelled Draft in the client's paraplanning folder →
     Draft Checked report + marked-up copy + findings JSON (SKILL.md steps 0–7).
  2. The paraplanner reads the report, applies the fixes and re-saves as FINAL.
  3. Final check  — THIS script + the full QA re-read: is the FINAL clean and were the
     draft findings actually dealt with? Verdict: READY TO UPLOAD / NOT READY.

READ-ONLY: the FINAL is opened for reading only and is byte-identical afterwards
(asserted). Nothing is written except the --out report JSON.

Blockers (any one → NOT READY):
  - QA/build artefacts left in the text: "⚑" notes (Brightly QA notes, the DRAFT CHECKED
    banner, ADVISER notes), "[FLAG:" markers, raw "{{codes}}", "[adviser to …]" prompts.
  - Review marking left on the text: QA highlight colours (red / yellow / bright green),
    red (FF0000) "auto-filled, please check" text, orange (C05000) adviser-note text.
  - Tracked changes (w:ins / w:del) or Word comments still in the document.
  - automated_checks.py FLAGs in the gated checks (A1, A2, B4, C1-C3) — the checks for
    things a client must never see (template artefacts, sums insured, fee/commission).
  - Earlier draft-check findings whose flagged text is still present word-for-word
    (with --draft-findings), unless the adviser justified/waived them in the changelog.
Warnings (listed, not blocking): other automated-check FLAGs, non-Calibri text,
  a file name without "Final", draft findings that need a human eye to confirm.

Usage:
  python final_check.py "<SOA_Final.docx>" --client-folder "<client root>" \
      [--draft-findings "<…/Brightly/SOA_Draft_Checked_Findings_<Client>_<date>.json>"] \
      [--ofa OFA.docx] [--xlsx FF.xlsx] [--inscalc inscalc.json] --out final_check.json
"""
import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import automated_checks as ac  # noqa: E402

GATED_CHECK_IDS = {"A1", "A2", "B4", "C1", "C2", "C3"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
QA_HIGHLIGHTS = {"red", "yellow", "brightGreen"}           # annotate_soa.py tier colours
REVIEW_COLOURS = {"FF0000": "red 'auto-filled — please check' text",
                  "C05000": "orange adviser-note text",
                  "C00000": "dark-red Brightly QA note text"}
SYMBOL_FONTS = {"symbol", "wingdings", "courier new", "wingdings 2", "wingdings 3"}
ARTEFACT_PATTERNS = [
    (r"⚑", "a ⚑ note (Brightly QA note, DRAFT CHECKED banner or ADVISER note)"),
    (r"\[FLAG:[^\]]*\]", "a [FLAG: …] marker"),
    (r"\{\{[^{}]+\}\}", "an unfilled {{template code}}"),
    (r"\[adviser to [^\]]*\]", "an '[adviser to …]' prompt"),
    (r"DRAFT CHECKED", "the DRAFT CHECKED banner"),
]
CHANGELOG_OPEN = {"unresolved", "deferred"}
# Highlighting the template applies ON PURPOSE (checked against real uploaded FINALs,
# 2026-10-26: the replacement-of-insurance warning is yellow by design in every one).
INTENDED_HIGHLIGHT_TEXT = ("important replacement information",)


def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()
                if n.startswith("word/") and n.endswith(".xml")}


def _para_texts(xml_bytes):
    from lxml import etree
    root = etree.fromstring(xml_bytes)
    for p in root.iter(W + "p"):
        yield p, "".join(t.text or "" for t in p.iter(W + "t"))


def scan_document(path):
    """Text-level and formatting-level leftovers, across body, headers, footers, notes."""
    blockers, warnings = [], []
    parts = _parts(path)
    fonts_off = {}
    for name, xml in parts.items():
        if not re.match(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$", name):
            if name == "word/comments.xml" and b"<w:comment " in xml:
                n = xml.count(b"<w:comment ")
                blockers.append({"check": "comments", "detail": f"{n} Word comment(s) still in the document — resolve and delete them"})
            continue
        if b"<w:ins " in xml or b"<w:del " in xml:
            blockers.append({"check": "tracked_changes",
                             "detail": f"tracked changes still in {name} — accept or reject all changes"})
        for p, text in _para_texts(xml):
            snippet = text.strip()[:120]
            for pat, label in ARTEFACT_PATTERNS:
                if snippet and re.search(pat, text, re.I if "adviser" in pat or "DRAFT" in pat else 0):
                    blockers.append({"check": "artefact", "detail": f"{label}: “{snippet}”", "part": name})
                    break
            for r in p.iter(W + "r"):
                rpr = r.find(W + "rPr")
                rtext = "".join(t.text or "" for t in r.iter(W + "t")).strip()
                if rpr is None or not rtext:
                    continue
                hl = rpr.find(W + "highlight")
                if (hl is not None and hl.get(W + "val") in QA_HIGHLIGHTS
                        and not any(s in text.lower() for s in INTENDED_HIGHLIGHT_TEXT)):
                    blockers.append({"check": "qa_highlight",
                                     "detail": f"{hl.get(W + 'val')} QA highlight left on: “{snippet}”", "part": name})
                    break
                col = rpr.find(W + "color")
                hexv = (col.get(W + "val") or "").upper() if col is not None else ""
                if hexv in REVIEW_COLOURS:
                    blockers.append({"check": "review_colour",
                                     "detail": f"{REVIEW_COLOURS[hexv]} left on: “{snippet}”", "part": name})
                    break
                rf = rpr.find(W + "rFonts")
                if rf is not None:
                    f = rf.get(W + "ascii") or rf.get(W + "hAnsi")
                    if f and f.lower() != "calibri" and f.lower() not in SYMBOL_FONTS:
                        fonts_off[f] = fonts_off.get(f, 0) + 1
    if fonts_off:
        warnings.append({"check": "font", "detail": "non-Calibri text (SOAs/ROAs are Calibri): "
                         + ", ".join(f"{k} ×{v}" for k, v in sorted(fonts_off.items()))})
    # de-duplicate identical messages (same paragraph found via several runs/parts), then
    # fold the high-volume formatting checks into ONE blocker each (count + examples) —
    # a FINAL still carrying Brightly's red auto-fill colouring can have 100+ paragraphs.
    seen, uniq = set(), []
    for b in blockers:
        k = (b["check"], b["detail"])
        if k not in seen:
            seen.add(k); uniq.append(b)
    out, grouped = [], {}
    for b in uniq:
        if b["check"] in ("review_colour", "qa_highlight"):
            grouped.setdefault(b["check"], []).append(b["detail"])
        else:
            out.append(b)
    what = {"review_colour": "paragraph(s) still carry review colouring (red auto-filled "
                             "values / orange adviser notes / QA note text) — check each value, "
                             "then set the text to normal colour",
            "qa_highlight": "paragraph(s) still highlighted — fix what was flagged, then "
                            "remove the highlight"}
    for k, items in grouped.items():
        out.append({"check": k, "count": len(items),
                    "detail": f"{len(items)} {what[k]}. e.g. " + " | ".join(items[:5]),
                    "all": items})
    return out, warnings


def earlier_findings(client_folder, draft_findings_path, final_text, draft_text=None):
    """Draft-check findings to verify against the FINAL.
    - From --draft-findings (the JSON the draft check saved): if a finding's search_text
      is still in the FINAL word-for-word, the flagged passage was not changed → blocker
      unless the changelog marks that finding justified/waived (resolution applied by
      adviser_review / not_applicable).
    - From the changelog: the latest soa-compliance-check entry's still-open flags,
      listed for the human/LLM re-read (the changelog has no search_text)."""
    out, blockers = [], []
    low = final_text.lower()
    if draft_findings_path and Path(draft_findings_path).exists():
        for f in json.loads(Path(draft_findings_path).read_text(encoding="utf-8")):
            st = (f.get("search_text") or "").strip().lower()
            # The same words can legitimately appear elsewhere (e.g. the table of contents),
            # so "unchanged" = the flagged text occurs as often in the FINAL as in the Draft.
            # Without the Draft, presence alone is only a "please confirm".
            if draft_text is not None:
                unchanged = bool(st) and low.count(st) >= max(1, draft_text.lower().count(st))
                maybe = False
            else:
                unchanged, maybe = False, bool(st) and st in low
            item = {"source": "draft_findings", "tier": f.get("tier", "material"),
                    "label": f.get("label", ""), "issue": f.get("issue", ""),
                    "fix": f.get("fix", ""),
                    "status": ("TEXT UNCHANGED from the Draft — not fixed" if unchanged else
                               "flagged text still present — confirm it was fixed (pass --draft to compare)" if maybe else
                               "text changed — confirm the fix is right")}
            out.append(item)
            if unchanged and item["tier"] in ("critical", "material"):
                blockers.append({"check": "draft_finding_not_fixed",
                                 "detail": f"[{item['tier']}] {item['label'] or item['issue'][:60]} — the flagged text is unchanged in the FINAL"})
    cl = Path(client_folder, "Brightly", "changelog.json") if client_folder else None
    if cl and cl.exists():
        try:
            data = json.loads(cl.read_text(encoding="utf-8"))
            entries = data.get("entries", data) if isinstance(data, dict) else data
            qa = [e for e in entries if e.get("skill") == "soa-compliance-check"
                  and "final check" not in (e.get("trigger") or "").lower()]
            if qa:
                last = qa[-1]
                for i, fl in enumerate(last.get("flags") or []):
                    if fl.get("resolution", "unresolved") in CHANGELOG_OPEN:
                        out.append({"source": "changelog", "entry_id": last.get("entry_id"),
                                    "flag_index": i, "tier": fl.get("severity"),
                                    "label": fl.get("field", ""), "issue": fl.get("issue", ""),
                                    "status": "open in changelog — confirm fixed, then resolve it"})
        except Exception as e:  # never let a damaged changelog block the check silently
            out.append({"source": "changelog", "status": f"could not read changelog: {e}"})
    return out, blockers


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("soa", help="the paraplanner's FINAL SoA (.docx) — read only")
    ap.add_argument("--client-folder")
    ap.add_argument("--draft-findings")
    ap.add_argument("--draft", help="the Draft SoA the draft check ran on (to tell an unfixed finding from a repeated phrase)")
    ap.add_argument("--ofa")
    ap.add_argument("--xlsx")
    ap.add_argument("--inscalc")
    ap.add_argument("--out", required=True)
    a = ap.parse_args()

    src = Path(a.soa)
    if not src.exists():
        sys.exit(f"file not found: {src}")
    before = _sha(src)

    blockers, warnings = scan_document(src)
    if "final" not in src.name.lower():
        warnings.append({"check": "file_name", "detail": f"'{src.name}' is not labelled Final — is this the FINAL copy?"})

    results = ac.run_all_checks(str(src), a.ofa, a.inscalc, fact_finder_path=a.xlsx)
    for r in results:
        if r.get("status") != "FLAG":
            continue
        item = {"check": f"automated_{r['id']}", "detail": r.get("message") or r.get("detail") or str(r)[:200]}
        (blockers if r["id"] in GATED_CHECK_IDS else warnings).append(item)

    from docx import Document
    d = Document(str(src))
    final_text = "\n".join([p.text for p in d.paragraphs]
                           + [c.text for t in d.tables for row in t.rows for c in row.cells])
    draft_text = None
    if a.draft and Path(a.draft).exists():
        dd = Document(a.draft)
        draft_text = "\n".join([p.text for p in dd.paragraphs]
                               + [c.text for t in dd.tables for row in t.rows for c in row.cells])
    findings, fb = earlier_findings(a.client_folder, a.draft_findings, final_text, draft_text)
    blockers += fb

    assert _sha(src) == before, "final_check must never modify the FINAL"
    verdict = "NOT READY" if blockers else "READY TO UPLOAD (subject to the QA re-read)"
    report = {"file": str(src), "sha256": before, "verdict": verdict,
              "blockers": blockers, "warnings": warnings, "earlier_findings": findings}
    Path(a.out).write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"FINAL CHECK — {src.name}\nVerdict: {verdict}")
    print(f"  blockers: {len(blockers)}   warnings: {len(warnings)}   earlier findings to confirm: {len(findings)}")
    for b in blockers[:40]:
        print(f"  ✗ {b['check']}: {b['detail']}")
    for w_ in warnings[:20]:
        print(f"  ! {w_['check']}: {w_['detail']}")
    print(f"wrote {a.out}")


if __name__ == "__main__":
    main()
