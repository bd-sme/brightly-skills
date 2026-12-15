#!/usr/bin/env python3
"""
Regression test (2026-10-26, paraplanner report — Charlotte): the needs-analysis
caveat box after the insurance needs tables

  "Where information is either incorrect or not provided, this insurance needs
   analysis will not provide proper coverage…" / "…70% of your wages." /
  "As we have not been provided with all the required information…"

was REMOVED for every client with insurance in scope and SHOWN for clients with
insurance out of scope — exactly backwards.

Cause (Master_SOA_Template.docx): a stray {{EndDeleteIfNoScopedInsurance}} on the line
above the box ended the insurance block early (so out-of-scope clients kept the box),
and a second copy of the tag sat INSIDE the box (so a kept block deleted the whole box,
because apply_conditional_deletions drops any body element containing a tag). Fixed by
removing the tag from the box and closing the block on its own line after the box.

Run: python3 tests/test_needs_analysis_caveat_box_scope.py
"""
import contextlib
import io
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))

from docx import Document  # noqa: E402
import soatool as s  # noqa: E402

TPL = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
LIB = REPO_ROOT / "newsoatool" / "scenario_library.docx"
BOX = ("Where information is either incorrect or not provided",
       "calculated based on 70% of your wages",
       "As we have not been provided with all the required information")


def _text(scenario):
    cond = {"DeleteIfNoScopedInsurance": scenario in {"5", "6"},
            "DeleteIfNoInsuranceAdvice": scenario in {"5", "6"},
            "DeleteIfNoScopedTrauma": scenario in {"5", "6"}}
    lib = s.read_scenario_library(LIB.read_bytes())
    with contextlib.redirect_stdout(io.StringIO()):
        out = s.process_soa(TPL.read_bytes(), {}, cond, scenario_library=lib, scenario_num=scenario)
    out = out[0] if isinstance(out, tuple) else out
    out = out.getvalue() if hasattr(out, "getvalue") else out
    d = Document(io.BytesIO(out))
    return "\n".join([p.text for p in d.paragraphs]
                     + [c.text for t in d.tables for r in t.rows for c in r.cells])


def test_caveat_box_follows_insurance_scope(failures):
    for scen in ("1", "4", "5", "6", "7"):
        text = _text(scen)
        shown = [b for b in BOX if b in text]
        if scen in {"5", "6"} and shown:
            failures.append(f"scenario {scen} (insurance out of scope): caveat box should be removed")
        if scen not in {"5", "6"} and len(shown) != len(BOX):
            failures.append(f"scenario {scen} (insurance in scope): caveat box missing {set(BOX) - set(shown)}")
        if "{{" in text and "EndDeleteIfNoScopedInsurance" in text:
            failures.append(f"scenario {scen}: raw EndDeleteIfNoScopedInsurance tag left in the SOA")


def main():
    failures = []
    test_caveat_box_follows_insurance_scope(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
