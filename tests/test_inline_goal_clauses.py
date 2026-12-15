#!/usr/bin/env python3
"""
Regression test (2026-11-10): recommendation sentences that quote a client goal inline
must take a SHORT clause, never the whole goal narrative.

Before: scenario 1's "…as it best supports your goal of {{InsuranceGoal}}." (and the
salary-sacrifice sentences quoting {{SuperGoal}} / {{SalarySacrificeGoal}}) received the
full KYC goal — often several paragraphs plus a red "⚑ Brightly Review" flag — mid-sentence.

Now they use {{InsuranceGoalClause}} / {{SuperGoalClause}} / {{SalarySacrificeGoalClause}}:
"your goal of <short goal>" when the goal is short and client-ready, else a neutral pointer
("your insurance goals outlined above"). The standalone goal paragraphs keep the full text.

Run: python3 -m pytest tests/test_inline_goal_clauses.py
"""
import io
import sys
import zipfile
import re
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402
from docx import Document  # noqa: E402

TEMPLATE = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
LIBRARY = REPO_ROOT / "newsoatool" / "scenario_library.docx"
LONG_FLAGGED = soatool._sanitize_goal_text(
    "You hold Death cover of $445,378 and TPD cover of $445,378 through your fund. You told us "
    "you are indifferent to the level of cover and asked only that we check the price: 'if there's "
    "cheaper, then there's cheaper.' The review will follow our standard insurance approach.")


@pytest.mark.parametrize("raw,want", [
    ("Make sure my family is looked after if something happens to me.",
     "your goal of make sure my family is looked after if something happens to me"),
    ("", "your insurance goals outlined above"),
    ("{{InsuranceGoal}}", "your insurance goals outlined above"),
    (LONG_FLAGGED, "your insurance goals outlined above"),
    ("You said you want cheaper cover", "your insurance goals outlined above"),
    (" ".join(["word"] * 41), "your insurance goals outlined above"),
])
def test_clause(raw, want):
    assert soatool.build_inline_goal_clause(raw, "your insurance goals outlined above") == want


def test_templates_use_the_clauses_not_the_full_goal():
    for path in (TEMPLATE, LIBRARY):
        x = zipfile.ZipFile(path).read("word/document.xml").decode("utf8")
        text = re.sub(r"<[^>]+>", "", x)
        for goal in ("InsuranceGoal", "SuperGoal", "SalarySacrificeGoal"):
            assert f"your goal of {{{{{goal}}}}}" not in text, f"{path.name} still quotes {{{{{goal}}}}} inline"
    lib = re.sub(r"<[^>]+>", "", zipfile.ZipFile(LIBRARY).read("word/document.xml").decode("utf8"))
    assert "best supports {{InsuranceGoalClause}}." in lib


def test_scenario_1_sentence_gets_the_short_clause():
    data = {"{{InsuranceGoal}}": LONG_FLAGGED, "{{SuperGoal}}": "Grow my super",
            "{{InsuranceGoalClause}}": soatool.build_inline_goal_clause(LONG_FLAGGED, "your insurance goals outlined above")}
    out, _ = soatool.process_soa(TEMPLATE.read_bytes(), data, {"DeleteIfNoScopedInsurance": False},
                                 scenario_library=soatool.DEFAULT_SCENARIO_LIBRARY, scenario_num="1")
    paras = [p.text for p in Document(io.BytesIO(out.getvalue())).paragraphs]
    rec = [p for p in paras if "best supports" in p]
    assert rec and rec[0].rstrip().endswith("as it best supports your insurance goals outlined above."), rec
    assert not any("best supports" in p and "Death cover" in p for p in paras)
