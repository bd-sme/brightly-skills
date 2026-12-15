#!/usr/bin/env python3
"""
kycnote holistic extension: holistic clients get extra sections; everyone else is unchanged.

Checks, using the synthetic Whitfield fixture:
  1. A normal (super and insurance) note has no holistic sections and keeps the standard
     fixed wording, and newsoatool's read_kyc_note() returns an empty `holistic` map.
  2. Adding holistic content renders the module sections in Section 1 and Section 2.
  3. newsoatool reads each module's scope, and its reading of the STANDARD goals and
     scope is identical with or without the holistic sections (no heading collisions).
  4. The optional fixed-line overrides (client_confirmed, recommendation_label,
     prepared_by) are used when set.

Run: python3 tests/test_kycnote_holistic.py
"""
import copy
import json
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "kycnote" / "scripts"))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import build_kyc  # noqa: E402
import soatool    # noqa: E402
from docx import Document  # noqa: E402

FIXTURE = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield" / "_kyc_content.json"

HOLISTIC = {
    "note": "Household-level modules, shared with the partner's note.",
    "modules": {
        "cash_flow": {"scope": "In Scope", "narrative": ["You said 'we spend more than we'd like'."],
                      "paraplanning": ["No bank statements yet (requested 1 Nov)."], "open_items": ["Monthly surplus?"]},
        "mortgage_debt": {"scope": "Optional extra — not activated", "narrative": ["Your broker handles your loans."]},
        "education_funding": {"scope": "In Scope", "narrative": ["Two children start school next year."]},
        "wider_estate": {"scope": "Not in Scope — client declined", "narrative": ["You have a solicitor for this."]},
    },
}
DISCUSSION = {"cash_flow": "The client described the household budget.",
              "education_funding": "School fees were discussed."}


def _build(content):
    tmp = tempfile.mkdtemp()
    out = Path(tmp) / "kyc.docx"
    build_kyc.build(content, str(out))
    return [p.text for p in Document(str(out)).paragraphs], soatool.read_kyc_note(out.read_bytes())


def test_normal_note_unchanged(failures):
    texts, kyc = _build(json.loads(FIXTURE.read_text(encoding="utf-8")))
    if any(t.startswith(("Holistic Advice", "Cash Flow & Budgeting")) for t in texts):
        failures.append("normal note shows holistic sections")
    for want in ("Client confirmed comfortable: Yes", "File note prepared by: Thomas Strmecki"):
        if want not in texts:
            failures.append(f"normal note lost the standard line {want!r}")
    if not any(t.startswith("Tom's final recommendation: ") for t in texts):
        failures.append("normal note lost the 'Tom's final recommendation' label")
    if kyc.get("holistic") != {}:
        failures.append(f"normal note: holistic should be empty, got {kyc.get('holistic')!r}")


def test_holistic_sections_render_and_read(failures):
    base = json.loads(FIXTURE.read_text(encoding="utf-8"))
    _, plain = _build(copy.deepcopy(base))
    c = copy.deepcopy(base)
    c["section1"]["holistic"] = HOLISTIC
    c["section2"]["holistic_discussion"] = DISCUSSION
    texts, kyc = _build(c)
    for want in (build_kyc.HOLISTIC_HEADING, "Cash Flow & Budgeting — In Scope",
                 "Mortgage & Debt — Optional extra — not activated", "Education Funding — In Scope",
                 "Wider Estate Planning — Not in Scope — client declined", "For the paraplanner:",
                 "Still to confirm:", build_kyc.HOLISTIC_DISCUSSION_HEADING):
        if want not in texts:
            failures.append(f"holistic note missing {want!r}")
    # module order follows HOLISTIC_MODULES, and Advice Fees stays after the discussion
    order = [texts.index(h) for h in ("Cash Flow & Budgeting — In Scope", "Mortgage & Debt — Optional extra — not activated",
                                      "Education Funding — In Scope") if h in texts]
    if order != sorted(order):
        failures.append("holistic modules out of order")
    if "Advice Fees" in texts and texts.index(build_kyc.HOLISTIC_DISCUSSION_HEADING) > texts.index("Advice Fees"):
        failures.append("Advice Fees should follow the holistic discussion")
    want_scope = {"cash_flow": "in", "mortgage_debt": "out", "education_funding": "in", "wider_estate": "out"}
    got_scope = {k: v["scope"] for k, v in kyc.get("holistic", {}).items()}
    if got_scope != want_scope:
        failures.append(f"holistic scope read as {got_scope!r}, expected {want_scope!r}")
    if kyc["scope"] != plain["scope"]:
        failures.append(f"standard scope changed by holistic sections: {kyc['scope']!r} vs {plain['scope']!r}")
    if kyc["goals"] != plain["goals"]:
        failures.append("standard goal text changed by holistic sections")
    if (kyc["risk_profile"], kyc["meta"]["model"]) != (plain["risk_profile"], plain["meta"]["model"]):
        failures.append("risk profile or model changed by holistic sections")


def test_fixed_line_overrides(failures):
    c = json.loads(FIXTURE.read_text(encoding="utf-8"))
    c["section1"]["risk_profile"]["client_confirmed"] = "Not confirmed."
    c["section1"]["risk_profile"]["recommendation_label"] = "Recommendation (to confirm)"
    c["section2"]["header"]["prepared_by"] = "Brightly, for review"
    texts, _ = _build(c)
    for want in ("Client confirmed comfortable: Not confirmed.", "File note prepared by: Brightly, for review"):
        if want not in texts:
            failures.append(f"override not applied: {want!r}")
    if not any(t.startswith("Recommendation (to confirm): ") for t in texts):
        failures.append("recommendation_label override not applied")


def main():
    fails = []
    for name, fn in sorted(globals().items()):
        if name.startswith("test_") and callable(fn):
            f = []
            fn(f)
            fails += [f"{name}: {m}" for m in f]
    for m in fails:
        print("FAIL", m, file=sys.stderr)
    print("PASS: kycnote holistic extension" if not fails else f"{len(fails)} failure(s)")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
