#!/usr/bin/env python3
"""
Regression test (2026-10-29), adviser request: partial-rollover SOAs must say where the
client's contributions go and how the retained account keeps its insurance.

QA kept flagging partial-rollover SOAs that told the client to keep $10,000 in the old
fund "to ensure your insurance doesn't lapse" but never said: that SG / salary sacrifice
keep going into the retained fund, how that account pays its premiums, or the client's
concessional-cap position (the cap facts from the KYC were dropped).

Now, inside the partial-rollover section only: a "Contributions and your retained …
account" block — SG to the retained fund by default, or the SG-to-DASH wording with
config "sg_destination": "dash" — plus a year-aware concessional-cap sentence.

Run: python3 tests/test_partial_rollover_contributions.py
"""
import contextlib
import io
import sys
from datetime import date
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "shared"))
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))

from docx import Document  # noqa: E402
import soatool as s  # noqa: E402

TPL = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"
LIB = REPO_ROOT / "newsoatool" / "scenario_library.docx"
RETAINED = "Your employer should continue to pay your superannuation guarantee contributions"
TO_DASH = "will be paid into your DASH account"
CAP_LINE = "count toward the same concessional contributions cap of $32,500 for financial year 2026/27"


def test_cap_is_year_aware(failures):
    cases = [(date(2026, 10, 29), ("2026/27", 32_500)),
             (date(2026, 3, 1), ("2025/26", 30_000)),
             (date(2025, 7, 1), ("2025/26", 30_000))]
    for d, want in cases:
        if s.concessional_cap(d) != want:
            failures.append(f"concessional_cap({d}) = {s.concessional_cap(d)}, expected {want}")
    label, cap = s.concessional_cap(date(2030, 8, 1))
    if "adviser to confirm" not in label or cap != max(s.CONCESSIONAL_CAPS.values()):
        failures.append("a year past the cap table must use the latest cap AND ask the adviser to confirm")


def test_cap_position_wording(failures):
    if s.concessional_position(30_000, 32_500) != "This is within the cap.":
        failures.append("within-cap sentence wrong")
    over = s.concessional_position(37_400, 30_000)
    if "approximately $7,400" not in over or "[adviser to" not in over:
        failures.append(f"over-cap sentence must state the excess and prompt the adviser: {over!r}")


def _soa_text(rollover, sg_to_dash):
    data = {"{{RetainedFund}}": "Team Super", "{{SalarySacrificeClause}}": " and your salary sacrifice contributions",
            "{{ConcessionalCap}}": "$32,500", "{{ConcessionalCapYear}}": "2026/27",
            "{{ConcessionalTotal}}": "$37,400",
            "{{ConcessionalCapPosition}}": s.concessional_position(37_400, 32_500)}
    cond = {"DeleteIfFullRollover": rollover == "Full", "DeleteIfPartialRollover": rollover == "Partial",
            "DeleteIfSGToDash": sg_to_dash, "DeleteIfSGToRetained": not sg_to_dash}
    lib = s.read_scenario_library(LIB.read_bytes())
    with contextlib.redirect_stdout(io.StringIO()):
        out = s.process_soa(TPL.read_bytes(), data, cond, scenario_library=lib, scenario_num="2")
    out = out[0] if isinstance(out, tuple) else out
    out = out.getvalue() if hasattr(out, "getvalue") else out
    return "\n".join(p.text for p in Document(io.BytesIO(out)).paragraphs)


def test_template_block(failures):
    t = _soa_text("Partial", sg_to_dash=False)
    if RETAINED not in t or TO_DASH in t:
        failures.append("partial rollover (default): expected ONLY the SG-to-retained-fund wording")
    if "contributions and your salary sacrifice contributions into this account" not in t:
        failures.append("salary-sacrifice clause not filled into the retained-fund wording")
    if CAP_LINE not in t or "approximately $37,400" not in t:
        failures.append("concessional-cap sentence missing or not filled")
    t = _soa_text("Partial", sg_to_dash=True)
    if TO_DASH not in t or RETAINED in t:
        failures.append("sg_destination=dash: expected ONLY the SG-to-DASH wording")
    t = _soa_text("Full", sg_to_dash=False)
    if "Contributions and your retained" in t or CAP_LINE in t:
        failures.append("full rollover: the retained-account block must not appear")
    if "{{" in t:
        failures.append("raw {{code}} left in the SOA")


def main():
    failures = []
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
