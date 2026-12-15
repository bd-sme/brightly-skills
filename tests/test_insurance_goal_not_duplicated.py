#!/usr/bin/env python3
"""
Regression test (2026-11-10, paraplanner): the client's insurance goal printed twice in the
SOA's "Your Goals and Objectives" list — once from the master template (before the
superannuation goal) and again from the insurance scenario's "b" block (after it). Flagged
KYC narrative made the first copy a long block of red text.

Now the master's copy is dropped whenever the scenario carries its own (scenarios 1-4, 7);
scenarios 5 and 6 have no insurance goal in their "b" block, so the master's copy stays and
the goal still appears exactly once.

Run: python3 -m pytest tests/test_insurance_goal_not_duplicated.py
"""
import io
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
import soatool  # noqa: E402
from docx import Document  # noqa: E402

TEMPLATE = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
INS, SUP = "INSURANCE-GOAL-TEXT", "SUPER-GOAL-TEXT"


def _build(scenario):
    data = {"{{InsuranceGoal}}": INS, "{{SuperGoal}}": SUP}
    out, _ = soatool.process_soa(TEMPLATE.read_bytes(), data, {"DeleteIfNoScopedInsurance": False},
                                 scenario_library=soatool.DEFAULT_SCENARIO_LIBRARY, scenario_num=str(scenario))
    return [p.text for p in Document(io.BytesIO(out.getvalue())).paragraphs]


@pytest.mark.parametrize("scenario", ["1", "2", "3", "4", "7"])
def test_scenario_copy_kept_master_copy_dropped(scenario):
    paras = _build(scenario)
    # Standalone goal paragraphs only: a few recommendation sentences also quote the goal
    # inline ("...best supports your goal of {{InsuranceGoal}}"), which isn't a goals-list entry.
    ins = [i for i, p in enumerate(paras) if p.strip() == INS]
    sup = [i for i, p in enumerate(paras) if p.strip() == SUP]
    assert len(ins) == 1, f"scenario {scenario}: insurance goal appears {len(ins)} times"
    assert sup and ins[0] > sup[0], "the remaining copy should be the scenario's, after the super goal"
    assert sum(1 for p in paras if p.strip().rstrip(":").strip() == "Insurance goals") == 1


@pytest.mark.parametrize("scenario", ["5", "6"])
def test_master_copy_kept_when_scenario_has_none(scenario):
    paras = _build(scenario)
    assert sum(p.strip() == INS for p in paras) == 1, f"scenario {scenario}: insurance goal must still appear once"


def test_no_scenario_is_a_no_op():
    assert soatool.drop_duplicate_insurance_goal(Document(str(TEMPLATE))) == 0
