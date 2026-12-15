#!/usr/bin/env python3
"""Prosperum native templates (newsoatool/prosperum_native/).

Built from Prosperum's own 2026 documents (Prosperum Template Specs), not rebranded Brightday masters. Checks:
- every templates/*.docx matches what build.py makes from its wording/*.json (rebuild after editing wording);
- every examples/*.json fills with no unfilled {{Code}} and passes the defect lint;
- the guards that stop a wrong document (each was a real defect in 2026 Prosperum documents) still fire;
- the switch-ROA banks are chosen by the numbers, not printed whole.

Run: python3 tests/test_prosperum_native.py   (or pytest)
"""
import copy
import glob
import json
import os
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
PN = REPO_ROOT / "newsoatool" / "prosperum_native"
sys.path[:0] = [str(PN), str(REPO_ROOT / "shared")]
import build as B  # noqa: E402
import calc as C  # noqa: E402
import calc_ofa as O  # noqa: E402
import calc_switch as S  # noqa: E402
import fill as F  # noqa: E402
from docx import Document  # noqa: E402

PROFILE = {"Domestic Cash": 5, "Domestic Fixed Interest": 35, "Domestic Equity": 30, "Domestic Property": 5,
           "International Equity": 25}


def doc_text(path_or_doc):
    d = Document(path_or_doc) if isinstance(path_or_doc, (str, Path)) else path_or_doc
    out = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            out.append(" | ".join(c.text for c in row.cells))
    return "\n".join(out)


def example(name):
    return json.load(open(PN / "examples" / f"{name}.json", encoding="utf-8"))


def blocked(fn, *a, **k):
    try:
        fn(*a, **k)
    except C.Blocked:
        return True
    return False


def test_templates_match_wording(failures):
    names = [Path(p).stem for p in glob.glob(str(PN / "wording" / "*.json"))]
    if not names:
        failures.append("no wording files")
    saved_out = B.OUT
    with tempfile.TemporaryDirectory() as tmp:
        B.OUT = tmp
        try:
            for n in names:
                fresh = doc_text(B.build(n))
                committed = PN / "templates" / f"{n}.docx"
                if not committed.exists():
                    failures.append(f"templates/{n}.docx missing: run build.py {n}")
                elif doc_text(committed) != fresh:
                    failures.append(f"templates/{n}.docx is stale: run python3 newsoatool/prosperum_native/build.py {n}")
        finally:
            B.OUT = saved_out


def test_examples_fill_clean(failures):
    for path in glob.glob(str(PN / "examples" / "*.json")):
        name = Path(path).stem
        inputs = json.load(open(path, encoding="utf-8"))
        if F.bda_covers(name):                      # Brightday Australia covers it: must refuse, and still be valid
            if not blocked(F.build, inputs):
                failures.append(f"{name}: Brightday Australia covers this document, so fill must refuse it")
        try:
            doc, missing = F.build(inputs, respect_precedence=False)
        except C.Blocked as e:
            failures.append(f"{name}: BLOCKED {e}")
            continue
        if missing:
            failures.append(f"{name}: unfilled {missing}")
        text = doc_text(doc)
        for bad in ("{{", "[If", "$Err", "DO NOT USE", "recommedning", "objectives, well as", "Director or Banyan",
                    "deemed not applicable", "Reference Day", "I/we"):
            if bad in text:
                failures.append(f"{name}: contains {bad!r}")


def test_brightday_comes_first(failures):
    """The native documents are gap fillers: anything Brightday Australia has a template for must defer to it."""
    import practice as PR
    rec = PR.load("prosperum")
    if F.bda_covers("roa_no_change") is None:
        failures.append("roa_no_change must defer to Brightday's roa_fill.py (practices.json prosperum.roa_template is set)")
    for gap in ("roa_switch", "ofa", "review_pre", "review_post", "review_agenda"):
        rule = json.load(open(PN / "precedence.json", encoding="utf-8"))["documents"][gap]
        if rec.get(rule["defer_to_key"]) and F.bda_covers(gap) is None:
            failures.append(f"{gap}: Brightday template registered but native document not deferring")
    saved = PR.load
    try:                                   # registering a Brightday template retires the native gap filler automatically
        PR.load = lambda key=None: dict(saved(key), ofa_renewal_template="practices/prosperum/OFA_Renewal.docx")
        if not blocked(F.build, example("ofa")):
            failures.append("ofa must stand aside once a Brightday renewal template is registered")
    finally:
        PR.load = saved
    pn = {Path(p).stem for p in glob.glob(str(PN / "wording" / "*.json"))}
    unregistered = pn - set(json.load(open(PN / "precedence.json", encoding="utf-8"))["documents"])
    if unregistered:
        failures.append(f"every native document needs a precedence rule: {sorted(unregistered)}")


def test_no_change_allocation_rules(failures):
    doc, _ = F.build(example("roa_no_change"), respect_precedence=False)
    text = doc_text(doc)
    if "broadly in line" not in text:
        failures.append("joint entity within threshold should say 'broadly in line'")
    if "holds 30.00% more defensive assets" not in text:
        failures.append("SMSF outside threshold should state its variance, not 'broadly in line'")
    if "Rebalancing your portfolio" not in text:
        failures.append("variance outside threshold should add the rebalancing alternative")
    if "Total Portfolio Valuation | $736,000.00" not in text:
        failures.append("portfolio total should be $736,000.00 (N/A and zero rows dropped)")
    if "(DO NOT USE)" in text or "| N/A |" in text:
        failures.append("internal XPLAN labels / N/A rows must be cleaned")


def test_guards(failures):
    pf = example("roa_no_change")["portfolio"]
    if not blocked(C.allocation_parts, pf, {"profile": {}}):
        failures.append("a 0% risk profile must block (2026 docs printed 0.00% with 'broadly in line')")
    if not blocked(O.consent_dates, "2026-01-31", "2026-07-15"):
        failures.append("an OFA dated after anniversary + 150 days must block")
    if not blocked(O.fee_parts, [{"person": "A", "product": "X", "structure": "flat", "annual": 2200,
                                   "per_period": 180, "frequency": "Monthly"}], ["A"]):
        failures.append("monthly x 12 != annual must block")
    if not blocked(C.switch_checks, [{"amount": 10000}], [{"amount": 30000}], 0):
        failures.append("purchases not funded by sales + cash must block")
    inp = copy.deepcopy(example("roa_switch")); inp["cgt_total"] = 999999
    if not blocked(F.build, inp):
        failures.append("capital gain larger than sale proceeds must block")
    inp = copy.deepcopy(example("roa_no_change")); inp["PrimaryObjective"] = "growth [If recommending Pearl]"
    if not blocked(F.build, inp, respect_precedence=False):
        failures.append("a drafting bracket in client text must block")
    inp = copy.deepcopy(example("roa_no_change")); inp["switches"].pop("HasOngoingFee")
    if not blocked(F.build, inp, respect_precedence=False):
        failures.append("an unset switch must block rather than default silently")
    d = O.consent_dates("2026-09-30", "2026-10-15")
    if d["RenewalDeadline"] != "27 February 2027" or d["NextRenewalDeadline"] != "27 February 2028":
        failures.append(f"OFA dates wrong: {d}")


def test_switch_rules(failures):
    cur = [{"entity": "SF", "accounts": [{"name": "Wrap", "holdings": [
        {"name": "Cash", "class": "Domestic Cash", "value": 100000},
        {"name": "Shares Fund", "class": "Domestic Equity", "value": 100000, "mc_pct": 0.8}]}]}]
    td_only = [{"entity": "SF", "accounts": [{"name": "Wrap", "holdings": [
        {"name": "Cash", "class": "Domestic Cash", "value": 50000},
        {"name": "Term Deposit", "class": "Domestic Cash", "value": 50000},
        {"name": "Shares Fund", "class": "Domestic Equity", "value": 100000, "mc_pct": 0.8}]}]}]
    alloc = {"profile": PROFILE}
    sw, vals = S.derive(cur, td_only, alloc, [{"name": "Cash", "type": "cash", "amount": 50000}],
                        [{"name": "Term Deposit", "type": "td", "amount": 50000}])
    if sw["CashReduced"]:
        failures.append("cash into a term deposit is still cash: must not say 'reduced your overweight cash'")
    if sw["SharesTraded"] or sw["MoreGrowthRisk"] or sw["CostChange"]:
        failures.append(f"cash -> TD must not trigger brokerage, growth-risk or cost-change wording: {sw}")
    if not sw["TermOrCreditProduct"]:
        failures.append("a term deposit purchase must add the lock-in consequence")
    etf = [{"entity": "SF", "accounts": [{"name": "Wrap", "holdings": [
        {"name": "Cash", "class": "Domestic Cash", "value": 50000},
        {"name": "Global ETF", "class": "International Equity", "value": 50000, "mc_pct": 0.2},
        {"name": "Shares Fund", "class": "Domestic Equity", "value": 100000, "mc_pct": 0.8}]}]}]
    sw, vals = S.derive(cur, etf, alloc, [{"name": "Cash", "type": "cash", "amount": 50000}],
                        [{"name": "Global ETF", "type": "etf", "amount": 50000}])
    if not (sw["SharesTraded"] and sw["CashReduced"] and sw["MoreGrowthRisk"]):
        failures.append(f"cash -> ETF must disclose brokerage, reduced cash and growth risk: {sw}")
    if vals["CostDirection"] != "increase":
        failures.append("buying an ETF with cash increases management costs (2026 doc said 'decrease')")


def main():
    failures = []
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn(failures)
    for f in failures:
        print("FAIL:", f)
    print("OK" if not failures else f"{len(failures)} failure(s)")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
