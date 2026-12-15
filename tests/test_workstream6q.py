#!/usr/bin/env python3
"""
Acceptance test for Workstream 6q (2026-09-07) — the raw-KYC-narrative-in-goals
finding, from diffing draft SOAs against their human-approved final versions in
Uploads/ (a new investigation technique this session). Confirmed independently
on two real clients: read_kyc_note()'s goal fields ({{SuperGoal}} etc.) are the
RAW KYC section text verbatim, so unedited narrative — including a direct
client quote containing profanity — reached the client-facing "Your Goals and
Objectives" section unchanged. It also broke grammatically in the
Recommendation 1 rationale sentence, which spliced the same long raw text
mid-sentence ("...achieve your objective of You currently hold your
superannuation with...").

Two fixes, both in newsoatool and legacy soatool (same bug, same code shape):

1. _sanitize_goal_text(): masks a small profanity list unconditionally (defense
   in depth), then flags (never silently passes through) text that reads like
   unedited narrative rather than a short, client-ready goal statement — a
   narrative marker ("you mentioned", "you currently hold", ...), a quoted
   fragment, or just being long. This can't safely rewrite the text itself (no
   LLM reasoning available inside this plain script) — it makes the problem
   visible instead of letting it silently look finished.
2. The master template's Recommendation 1 rationale sentence no longer splices
   the raw goal text mid-sentence — it now references the goals listed above
   instead of re-quoting them.

Also covers the companion "binding non-lapsing" wording fix from the same
draft-vs-final diffs: every real client's final consistently upgrades "binding
death nomination" -> "binding non-lapsing death nomination" (DASH/Pearl
structurally supports non-lapsing nominations), while a nomination-TYPES
comparison table (Non-Binding / Non-Lapsing Binding / Binding Death Benefit
Nomination) must NOT be touched, since it exists specifically to distinguish
those three types.

Run: python3 tests/test_workstream6q.py
"""
import sys
import zipfile
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
WHITFIELD = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"


def test_profanity_is_masked(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    out = soatool._sanitize_goal_text("you said you have no fucking idea about retirement")
    if "fucking" in out.lower():
        failures.append(f"expected profanity masked, got: {out!r}")
    if "f******" not in out:
        failures.append(f"expected the masked form 'f******', got: {out!r}")


def test_narrative_with_quote_is_flagged(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    text = ("Your target retirement age is 64, giving you approximately 14 years "
            "in the market - 'I want to do things before I am too old to do them.' "
            "Your vision of retirement is to fund day-to-day living and travel.")
    out = soatool._sanitize_goal_text(text)
    if not out.startswith("⚑ Brightly Review:"):
        failures.append(f"expected a visible flag on unedited narrative with a "
                         f"quote, got: {out!r}")
    if text not in out:
        failures.append("expected the original text preserved after the flag "
                         "(never silently dropped)")


def test_short_clean_goal_is_left_untouched(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    text = "Your goal is to maximise the growth of your superannuation over your 14-year horizon."
    out = soatool._sanitize_goal_text(text)
    if out != text:
        failures.append(f"expected an already-clean short goal statement left "
                         f"untouched, got: {out!r}")


def test_already_flagged_text_not_double_flagged(failures):
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    once = soatool._sanitize_goal_text(
        "You mentioned you currently hold a very long-winded explanation that "
        "goes on and on and on and on and on and on and on and on for quite a "
        "while about your circumstances and goals in life generally speaking.")
    twice = soatool._sanitize_goal_text(once)
    if twice.count("⚑ Brightly Review:") > 1:
        failures.append(f"expected idempotent flagging (never doubled up), got: {twice!r}")


def test_legacy_soatool_has_the_same_fix(failures):
    sys.path.insert(0, str(REPO_ROOT / "soatool"))
    import soatool
    out = soatool._sanitize_goal_text("you said this is fucking great")
    if "fucking" in out.lower():
        failures.append(f"legacy soatool: expected profanity masked, got: {out!r}")


def test_templates_no_longer_splice_raw_goal_mid_sentence(failures):
    for label, path in [
        ("newsoatool", REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"),
        ("legacy soatool", REPO_ROOT / "soatool" / "Master_SOA_Template.docx"),
    ]:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        if "achieve your objective of {{SuperGoal}}" in xml:
            failures.append(f"{label}: still splices the raw {{{{SuperGoal}}}} text "
                             f"mid-sentence in the Recommendation 1 rationale")


def test_binding_non_lapsing_wording(failures):
    for label, path in [
        ("newsoatool Master", REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"),
        ("legacy soatool Master", REPO_ROOT / "soatool" / "Master_SOA_Template.docx"),
        ("newsoatool scenario_library", REPO_ROOT / "newsoatool" / "scenario_library.docx"),
        ("legacy soatool scenario_library", REPO_ROOT / "soatool" / "scenario_library.docx"),
    ]:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        import re
        # Every prose "binding death"/"binding nomination" must now say non-lapsing,
        # EXCEPT inside the nomination-types comparison table cells, which must be
        # preserved verbatim to keep distinguishing the three types.
        bare = re.findall(r'<w:t[^>]*>([^<]*)</w:t>', xml)
        DEFINITIONAL = {"non-binding death benefit nomination",
                         "non-lapsing binding death benefit nomination",
                         "binding death benefit nomination"}
        for run in bare:
            if run.strip().lower() in DEFINITIONAL:
                continue
            if re.search(r'\bbinding\s+death\b', run, re.IGNORECASE):
                failures.append(f"{label}: found a prose run still saying plain "
                                 f"'binding death' (should be 'binding non-lapsing "
                                 f"death'): {run!r}")
            if re.search(r'\bbinding\s+nomination\b', run, re.IGNORECASE):
                failures.append(f"{label}: found a prose run still saying plain "
                                 f"'binding nomination': {run!r}")
        # The types-comparison table (Master template only, not scenario_library)
        # must survive untouched.
        if "Master" in label:
            if not any(run.strip().lower() == "binding death benefit nomination" for run in bare):
                failures.append(f"{label}: the nomination-types comparison table's plain "
                                 f"'Binding Death Benefit Nomination' label is missing — "
                                 f"it may have been incorrectly rewritten")


def test_real_generation_flags_a_long_kyc_style_goal(failures):
    """Exercise the actual _run_generate path with a goal_overrides value shaped
    like a real KYC narrative dump, confirm the flag reaches the rendered SOA."""
    sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
    import soatool
    from docx import Document

    ff_path = WHITFIELD / "Fact_Finder_Whitfield.xlsx"
    template_path = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
    if not ff_path.exists() or not template_path.exists():
        failures.append("Whitfield Fact Finder or Master_SOA_Template.docx not found")
        return

    with tempfile.TemporaryDirectory() as tmp:
        config = {
            "fact_finder": str(ff_path),
            "soa_template": str(template_path),
            "risk_profile": "High Conviction",
            "model": "High Conviction",
            "platform": "Pearl X",
            "scenario": "2",
            "rollover_type": "Partial",
            "output_dir": tmp,
            "goals": {
                "super": ("You mentioned you currently hold your superannuation and "
                          "have 'just left it to do its own thing for years now' "
                          "without really looking at it closely."),
            },
        }
        soatool._run_generate(config)
        soa_candidates = list(Path(tmp).glob("SOA_Draft_*.docx"))
        if not soa_candidates:
            failures.append("no SOA draft produced by _run_generate")
            return
        doc = Document(str(soa_candidates[0]))
        full_text = "\n".join(p.text for p in doc.paragraphs)
        if "⚑ Brightly Review:" not in full_text or "unedited KYC narrative" not in full_text:
            failures.append("expected the raw-narrative goal to render with a visible "
                             "Brightly Review flag in the generated SOA")


def main():
    failures = []
    test_profanity_is_masked(failures)
    test_narrative_with_quote_is_flagged(failures)
    test_short_clean_goal_is_left_untouched(failures)
    test_already_flagged_text_not_double_flagged(failures)
    test_legacy_soatool_has_the_same_fix(failures)
    test_templates_no_longer_splice_raw_goal_mid_sentence(failures)
    test_binding_non_lapsing_wording(failures)
    test_real_generation_flags_a_long_kyc_style_goal(failures)

    if failures:
        print("FAIL: Workstream 6q acceptance tests", file=sys.stderr)
        for f in failures:
            print(f"  - {f}", file=sys.stderr)
        return 1
    print("PASS: Workstream 6q acceptance tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
