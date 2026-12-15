#!/usr/bin/env python3
"""
Estate planning beyond nominations: flag it for the adviser and paraplanner (2026-11-24).

A holistic client who wants estate work past super nominations and the will, while
"Wider estate planning" is not in scope, is flagged (never advised on, never dropped).

Checks:
  1. The detector finds real wishes and entity circumstances, and ignores the standard
     estate narrative (solicitor referrals for wills and powers of attorney), employers'
     "Pty Ltd", "trust in him", and the scope line itself.
  2. Wider estate planning in scope turns the check off (modules list or holistic map).
  3. kycnote: a holistic note gets the "Adviser Scope Check" section; a super-and-insurance
     note and a note with wider estate in scope don't; newsoatool's reading of the
     standard estate goal is unchanged by the new section.
  4. client-docs-summary: the "For the adviser" section appears from KYC text and from
     held trust or will documents, and not when wider estate is in scope.
  5. The vendored copies in kycnote and client-docs-summary match shared/estate_scope.py.

Run: python3 tests/test_estate_scope.py
"""
import copy
import json
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))
sys.path.insert(0, str(REPO_ROOT / "kycnote" / "scripts"))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "client-docs-summary" / "scripts"))
import estate_scope as ES  # noqa: E402
import build_kyc  # noqa: E402
import soatool    # noqa: E402
import build_summary  # noqa: E402
from docx import Document  # noqa: E402

FIXTURE = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "_kyc_content.json"
WISH = "He has no death benefit nomination and wants to put a trust in place to split his assets among his three children."
ENTITY = "Entities: Example Holdings Pty Ltd ATF Example Property Trust, and a discretionary trust with a corporate trustee."


def _topics(text):
    return {(h["level"], h["topic"]) for h in ES.detect(text)}


def test_detector(failures):
    t = _topics(WISH)
    if ("flag", "trust_wish") not in t or ("flag", "split_assets") not in t:
        failures.append(f"trust and split wish not found: {t}")
    if ("check", "entities") not in _topics(ENTITY):
        failures.append("trust/company ownership not found as a check")
    if not any(l == "flag" for l, _ in _topics("She expressed a wish to establish a testamentary trust for her son.")):
        failures.append("testamentary trust wish not found")
    quiet = [
        "You do not currently have a will or enduring power of attorney in place; we recommend you see a solicitor.",
        "You have two children aged 4 and 6, so a will, including guardianship arrangements, should be put in place.",
        "Sam is employed full-time as a site manager at Northwind Pty Ltd.",
        "We just put a lot of trust in him and didn't really push for updates.",
        "Estate Planning Goals — Scoped in — limited to superannuation beneficiary nominations and will",
        "Pat confirmed this split without hesitation, and that he would want his assets to go to his children.",
    ]
    for q in quiet:
        if ES.detect(q):
            failures.append(f"false positive: {q!r} -> {ES.detect(q)}")
    line = ES.summary_line(ES.detect([WISH, ENTITY]))
    if "client wants" not in line or "worth checking" not in line or "not in scope" not in line:
        failures.append(f"summary line incomplete: {line}")


def test_scope_gate(failures):
    if not ES.wider_estate_in_scope(modules=["Super and insurance", "Wider estate planning"]):
        failures.append("modules list with Wider estate planning not read as in scope")
    if ES.wider_estate_in_scope(modules=["Super and insurance", "Cash flow and budgeting"]):
        failures.append("modules without wider estate read as in scope")
    if not ES.wider_estate_in_scope(holistic={"wider_estate": {"scope": "in"}}):
        failures.append("holistic wider_estate 'in' not read as in scope")
    if ES.wider_estate_in_scope(holistic={"wider_estate": {"scope": "Not in Scope — client declined"}}):
        failures.append("declined wider estate read as in scope")


def _holistic_content(wider_scope=None):
    c = json.loads(FIXTURE.read_text(encoding="utf-8"))
    mods = {"cash_flow": {"scope": "In Scope", "narrative": ["You said you're going pay to pay."]}}
    if wider_scope:
        mods["wider_estate"] = {"scope": wider_scope, "narrative": ["You want a trust for the children."]}
    c["section1"]["holistic"] = {"modules": mods}
    c["section1"]["goals"]["estate_planning"]["narrative"] = list(c["section1"]["goals"]["estate_planning"]["narrative"]) + [WISH]
    return c


def _build(content):
    out = Path(tempfile.mkdtemp()) / "kyc.docx"
    build_kyc.build(content, str(out))
    return [p.text for p in Document(str(out)).paragraphs], soatool.read_kyc_note(out.read_bytes())


def test_kycnote_section(failures):
    texts, kyc = _build(_holistic_content())
    if build_kyc.ESTATE_CHECK_HEADING not in texts:
        failures.append("holistic note with a trust wish has no Adviser Scope Check section")
    if not any(WISH in t for t in texts if t.startswith("A trust")):
        failures.append("the client's words are not quoted in the scope check")
    if ES.DECISION not in texts:
        failures.append("decision line missing from the scope check")
    if "Adviser Scope Check" in kyc["goals"]["estate_planning"] or ES.DECISION in kyc["goals"]["estate_planning"]:
        failures.append("newsoatool reads the adviser scope check into the estate goal")
    if kyc["scope"].get("estate_planning") != "in":
        failures.append("estate scope changed by the scope check section")
    texts, _ = _build(_holistic_content(wider_scope="In Scope"))
    if build_kyc.ESTATE_CHECK_HEADING in texts:
        failures.append("scope check shown although wider estate planning is in scope")
    c = json.loads(FIXTURE.read_text(encoding="utf-8"))
    c["section1"]["goals"]["estate_planning"]["narrative"] = list(c["section1"]["goals"]["estate_planning"]["narrative"]) + [WISH]
    texts, _ = _build(c)
    if build_kyc.ESTATE_CHECK_HEADING in texts:
        failures.append("scope check shown on a super-and-insurance (non-holistic) note")
    c = _holistic_content()
    c["section1"]["goals"]["estate_planning"]["scope_flags"] = ["Wants the house left to her sister's children."]
    texts, _ = _build(c)
    if not any("Wants the house left to her sister" in t for t in texts):
        failures.append("model-listed scope_flags quote not shown")


def _summary_text(facts, kyc_texts=None):
    doc = build_summary.build(facts, {}, "Part 1 - 2026-11-24", kyc_texts=kyc_texts)
    out = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for r in t.rows:
            out.append(" | ".join(c.text for c in r.cells))
    return "\n".join(out)


FACTS = {
    "client": "Pat Example", "partners": ["Pat Example"], "generated": "2026-11-24T10:00:00",
    "scope": {"source_pdf": "Scoping notes.pdf", "meeting_date": "2026-11-19", "modules": ["Super and insurance", "Cash flow and budgeting"]},
    "documents": [{"file": "Docs/super.pdf", "type": "super_statement", "owners": ["Pat Example"], "flags": [], "period_end": "2026-06-30",
                   "parsed": {"fund": "ExampleSuper", "closing_balance": 12000.0, "period_end": "2026-06-30"}}],
    "checklist": [],
}


def test_summary_section(failures):
    head = "For the adviser: estate planning beyond nominations"
    if head in _summary_text(FACTS):
        failures.append("summary shows the estate section with nothing to flag")
    t = _summary_text(FACTS, kyc_texts=["Estate Planning Goals — Scoped in limited to beneficiaries", WISH])
    if head not in t or WISH not in t or ES.DECISION not in t:
        failures.append("summary estate section missing for a trust wish in the KYC note")
    f = copy.deepcopy(FACTS)
    f["documents"].append({"file": "Docs/family trust deed.pdf", "type": "will_poa", "owners": [], "flags": []})
    t = _summary_text(f)
    if head not in t or "family trust deed.pdf" not in t:
        failures.append("summary estate section missing for a held will/trust document")
    f["scope"]["modules"].append("Wider estate planning")
    if head in _summary_text(f, kyc_texts=[WISH]):
        failures.append("summary estate section shown although wider estate planning is in scope")


def test_vendored_copies(failures):
    canon = (REPO_ROOT / "shared" / "estate_scope.py").read_bytes()
    for p in (REPO_ROOT / "kycnote" / "scripts" / "estate_scope.py", REPO_ROOT / "client-docs-summary" / "scripts" / "estate_scope.py"):
        if not p.exists() or p.read_bytes() != canon:
            failures.append(f"{p.relative_to(REPO_ROOT)} differs from shared/estate_scope.py (copy it again)")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            fails += [f"{name}: {m}" for m in f]
    for m in fails:
        print("FAIL", m, file=sys.stderr)
    print("PASS: estate scope flag" if not fails else f"{len(fails)} failure(s)")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
