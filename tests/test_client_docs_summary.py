#!/usr/bin/env python3
"""Tests for client-docs-summary. Synthetic facts only; no client data lives in this repo."""
import io
import json
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "client-docs-summary", "scripts"))
import build_summary as S  # noqa: E402

FACTS = {
    "client": "Pat and Sam Example", "partners": ["Pat Example", "Sam Example"], "generated": "2026-11-04T10:00:00",
    "scope": {"source_pdf": "Scoping notes.pdf", "meeting_date": "2026-10-16", "modules": ["Cash flow and budgeting", "Education funding"]},
    "documents": [
        {"file": "Docs/payslip_aug.pdf", "type": "payslip", "owners": ["Sam Example"], "flags": [], "period_end": "2026-08-31", "group": "payslip|Sam Example",
         "parsed": {"employer": "Example Pty Ltd", "position": "Engineer", "annual_salary": 120000.0, "gross_this_pay": 10000.0, "gross_ytd": 20000.0, "net_this_pay": 2000.0, "super_lines": [], "split_deposits": []}},
        {"file": "Docs/super_old.pdf", "type": "super_statement", "owners": ["Pat Example"], "flags": [], "period_end": "2025-12-31", "group": "super_statement|1234",
         "parsed": {"fund": "ExampleSuper", "closing_balance": 10000.0, "period_end": "2025-12-31"}},
        {"file": "Docs/super_new.pdf", "type": "super_statement", "owners": ["Pat Example"], "flags": [], "period_end": "2026-06-30", "group": "super_statement|1234",
         "parsed": {"fund": "ExampleSuper", "closing_balance": 12000.0, "period_end": "2026-06-30"}},
        {"file": "Docs/shot.png", "type": "image", "owners": [], "flags": ["image_file: needs a visual read"]},
        {"file": "Docs/copy.pdf", "type": "payslip", "owners": [], "flags": ["duplicate_of:Docs/payslip_aug.pdf"]},
    ],
    "checklist": [{"module": "Education funding", "requested": "School fee schedules", "status": "missing", "detail": ""}],
}


def _text(doc):
    out = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for r in t.rows:
            out.append(" | ".join(c.text for c in r.cells))
    return "\n".join(out)


def test_summary_content(failures):
    t = _text(S.build(FACTS, {}, "Part 1 - 2026-11-04"))
    for must in ("Part 1 - 2026-11-04", "payslip_aug.pdf", "annual salary $120,000", "Education funding", "School fee schedules"):
        if must not in t:
            failures.append("missing from summary: %r" % must)
    if "copy.pdf" in t:
        failures.append("exact duplicates should not be listed as separate documents")


def test_follow_up_questions_listed(failures):
    facts = dict(FACTS, meeting_notes={
        "Cash flow and budgeting": {"notes_text": "", "follow_up_call": ["Emergency buffer they'd be comfortable holding"]},
        "Mortgage and debt": {"notes_text": "", "follow_up_call": ["Offset and redraw balances"]}})
    t = _text(S.build(facts, {}, "Part 1"))
    if "To ask on the follow-up call (no document needed)" not in t or "Emergency buffer they'd be comfortable holding" not in t:
        failures.append("follow-up questions for an in-scope module should be listed")
    if "Offset and redraw balances" in t:
        failures.append("follow-up questions for a module that is not in scope should not be listed")


def test_superseded_statement_is_noted(failures):
    t = _text(S.build(FACTS, {}, "Part 1"))
    if "earlier statement; latest is super_new.pdf" not in t:
        failures.append("older statement should point to the newer one")


def test_annotation_overrides_and_client_stated(failures):
    ann = {"shot.png": {"gathered": "Client-stated: expects a bonus", "used_for": "Cash flow"}}
    t = _text(S.build(FACTS, ann, "Part 2"))
    if "Client-stated: expects a bonus" not in t:
        failures.append("annotation text not used")


def test_unmatched_annotations_are_shown(failures):
    ann = {"Client-stated: leave": {"gathered": "Client-stated: on unpaid leave until March", "used_for": "Cash flow and budgeting"},
           "valuaton.pdf": {"gathered": "Home about $900,000", "used_for": "Assets"}}
    t = _text(S.build(FACTS, ann, "Part 2"))
    if "Information the client told us (no document)" not in t or "Client-stated: on unpaid leave until March" not in t:
        failures.append("a client-stated entry with no matching document must be listed")
    if "Home about $900,000" not in t or "no matching document found" not in t:
        failures.append("an annotation whose file name matches nothing must be shown and marked, not dropped")
    if "Information the client told us" in _text(S.build(FACTS, {"shot.png": {"gathered": "x"}}, "Part 3")):
        failures.append("the section should not appear when every annotation matches a document")


def test_never_overwrites_existing_tag(failures):
    with tempfile.TemporaryDirectory() as d:
        os.makedirs(os.path.join(d, "Brightly", "client-docs"))
        with open(os.path.join(d, "Brightly", "client-docs", "facts.json"), "w") as f:
            json.dump(FACTS, f)
        argv, old = sys.argv, sys.stdout
        try:
            sys.argv = ["x", "--client-folder", d, "--tag", "Part 1 - 2026-11-04"]
            sys.stdout = io.StringIO()
            rc1 = S.main()
            rc2 = S.main()
        finally:
            sys.argv, sys.stdout = argv, old
        if rc1 != 0 or rc2 != 2:
            failures.append("second run with the same tag must refuse (got %r, %r)" % (rc1, rc2))
        if not os.path.exists(os.path.join(d, "Brightly", "Client Document Summary - Part 1 - 2026-11-04.docx")):
            failures.append("summary not written to the Brightly folder")


def test_missing_facts_is_a_clear_error(failures):
    with tempfile.TemporaryDirectory() as d:
        argv, old = sys.argv, sys.stdout
        try:
            sys.argv = ["x", "--client-folder", d, "--tag", "Part 1"]
            sys.stdout = io.StringIO()
            rc = S.main()
            out = sys.stdout.getvalue()
        finally:
            sys.argv, sys.stdout = argv, old
        if rc != 2 or "client-docs-reader" not in out:
            failures.append("missing facts.json should exit 2 and say to run client-docs-reader")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            fails += ["%s: %s" % (name, m) for m in f]
    for m in fails:
        print("FAIL", m)
    print("%d failure(s)" % len(fails))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
