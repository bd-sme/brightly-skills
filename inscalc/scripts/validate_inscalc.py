#!/usr/bin/env python3
"""
validate_inscalc.py — Needs-analysis integrity gate for inscalc (N1 bulletproofing).

Runs AFTER Step 4/5 (the results JSON is built) and BEFORE the results are handed to
soatool. It catches the failure modes seen in live QA reviews:

  - Excel errors (#VALUE! etc.) that silently corrupt the needs analysis
  - a child age of 0 / phantom child-raising cost for a childless client
  - the "years of income to leave your family" input being inconsistent with the
    client's actual dependants (the sole-provider trap AND the no-dependants
    over-insurance trap)
  - income-replacement Life recommended where there is no financial dependant
  - the TPD income-replacement component not matching the IP benefit period
  - arithmetic that does not tie (a symptom of a corrupted cell or manual override)

Design: OBJECTIVE errors are hard FAILs (block the run). JUDGEMENT calls are emitted
as CONFIRM flags that the adviser must resolve — the gate never silently "fixes" a
sum insured, it forces a human decision and records it.

Usage:
    python3 validate_inscalc.py <results.json> [--ff-inputs <ff_inputs.json>] \
        [--write]            # merge a "validation" block back into <results.json>

Exit code 0 if no FAIL, 2 if any FAIL. CONFIRM/WARN flags never change the exit code
but must be surfaced to the adviser (see SKILL.md "Needs-analysis integrity gate").
"""
import argparse, io, json, sys, re

EXCEL_ERRORS = ("#VALUE!", "#REF!", "#DIV/0!", "#N/A", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")

# Proxy thresholds — deliberately conservative; borderline cases become CONFIRM flags,
# not silent decisions.
DEPENDENT_CHILD_MAX_AGE = 22        # a listed child at/under this age is treated as a dependant
SELF_SUPPORTING_PARTNER_INCOME = 30000  # partner gross >= this is treated as self-supporting
MAX_PLAUSIBLE_YEARS = 40            # years-to-leave above this is almost certainly a data slip


def _num(v):
    """Return a float if v is numeric, else None (strings, error text, blanks → None)."""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.replace("$", "").replace(",", "").strip()
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _find_excel_errors(obj, path=""):
    """Recursively yield (path, error_text) for any Excel error string anywhere in the JSON.

    2026-09-28 (Omri Roets): skips "overrides_applied" -- it holds human-authored
    audit-trail records ({field, value, who, date, reason}) written by the SME/
    adviser to explain a correction, and its free-text "reason" naturally quotes
    the very anomaly it's fixing (e.g. "the cell was #VALUE!"). Scanning it as if
    it were live calculator data produced a false-positive HARD FAIL that blocked
    the entire gate on the override's own explanation, not a real calculator error.
    """
    hits = []
    if path.endswith("overrides_applied") or ".overrides_applied" in path:
        return hits
    if isinstance(obj, dict):
        for k, v in obj.items():
            hits += _find_excel_errors(v, f"{path}.{k}" if path else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            hits += _find_excel_errors(v, f"{path}[{i}]")
    elif isinstance(obj, str):
        for e in EXCEL_ERRORS:
            if e in obj:
                hits.append((path, obj.strip()))
                break
    return hits


class Gate:
    def __init__(self):
        self.flags = []

    def add(self, severity, code, title, detail, adviser_action=""):
        self.flags.append({
            "severity": severity,            # FAIL | CONFIRM | WARN
            "code": code,
            "title": title,
            "detail": detail,
            "adviser_action": adviser_action,
        })

    @property
    def status(self):
        if any(f["severity"] == "FAIL" for f in self.flags):
            return "FAIL"
        if any(f["severity"] == "CONFIRM" for f in self.flags):
            return "CONFIRM"
        if any(f["severity"] == "WARN" for f in self.flags):
            return "WARN"
        return "PASS"


def dependant_picture(inputs):
    """Best-effort read of the client's dependant situation from the inputs block.
    Returns (dependent_children:list, partner_status:str, has_any_dependant:bool,
             ambiguous:bool). partner_status ∈ {none/single, dependent, self_supporting, unknown}."""
    ages = inputs.get("children_ages") or []
    dependent_children = [a for a in ages if _num(a) is not None and 0 < _num(a) <= DEPENDENT_CHILD_MAX_AGE]
    p_gross = _num(inputs.get("partner_gross_income"))
    ambiguous = False
    if p_gross is None:
        partner_status = "unknown"; ambiguous = True
    elif p_gross == 0:
        # 0 is ambiguous: no partner OR a non-working (dependent) partner. Force a confirm.
        partner_status = "dependent_or_none"; ambiguous = True
    elif p_gross >= SELF_SUPPORTING_PARTNER_INCOME:
        partner_status = "self_supporting"
    else:
        partner_status = "dependent"
    has_any_dependant = bool(dependent_children) or partner_status == "dependent"
    return dependent_children, partner_status, has_any_dependant, ambiguous


def income_replacement_present(life):
    """True if the Life recommendation carries an income-replacement component."""
    a = life.get("strategy_a_dime", {}) or {}
    return (_num(a.get("i_income")) or 0) > 0


def check(results, ff_inputs=None):
    g = Gate()
    inputs = results.get("inputs", {}) or {}

    # V1 — Excel errors anywhere (results JSON + optional ff_inputs). HARD FAIL.
    for src_name, src in (("results", results), ("ff_inputs", ff_inputs)):
        if src is None:
            continue
        for path, text in _find_excel_errors(src):
            g.add("FAIL", "V1_EXCEL_ERROR",
                  "Excel error in the needs-analysis data",
                  f"{src_name}:{path} = {text!r}. The calculator produced an error value; "
                  f"any figure downstream of it is unreliable.",
                  "Fix the offending Insurance Inputs cell, recalculate the calculator, and re-run inscalc. Do NOT present figures built on an error cell.")

    # V2 — required numeric inputs that came through non-numeric (after fallback).
    for key in ("current_age", "retirement_age", "annual_gross_income",
                "outstanding_mortgage", "other_debts"):
        if key in inputs and _num(inputs.get(key)) is None:
            g.add("FAIL", "V2_NON_NUMERIC",
                  f"'{key}' is not numeric",
                  f"inputs.{key} = {inputs.get(key)!r} after fallback.",
                  "Correct the Fact Finder value and re-run.")

    # V3 — child age 0 / phantom child-raising cost for a childless client.
    ages = inputs.get("children_ages") or []
    if any(_num(a) == 0 for a in ages):
        g.add("FAIL", "V3_CHILD_AGE_ZERO",
              "A child age of 0 was written to the calculator",
              "A 0 child-age is read as an infant and injects ~$315,000 of child-raising cost. "
              "Empty child slots must be left blank, not 0.",
              "Blank the zero child-age slot(s) in the calculator and re-run.")
    dependent_children, partner_status, has_any_dependant, ambiguous = dependant_picture(inputs)
    _life_block = results.get("life", {}).get("strategy_a_dime", {}) or {}
    child_raising = _num(_life_block.get("child_raising_total")) or 0
    if child_raising > 0 and not dependent_children and _life_block.get("in_scope") is not False:
        g.add("CONFIRM", "V3_CHILD_COST_NO_CHILD",
              "Child-raising cost in the Life need but no dependent child on file",
              f"life.strategy_a_dime.child_raising_total = {child_raising:,.0f} but no dependent child (age ≤ {DEPENDENT_CHILD_MAX_AGE}) is recorded.",
              "Confirm there is a dependent child; if not, remove the child-raising cost from the Life need.")

    # V4 — partner phantom $700 (only checkable if partner_at is present).
    p_gross = _num(inputs.get("partner_gross_income"))
    p_at = _num(inputs.get("partner_after_tax_income"))
    if p_gross == 0 and p_at not in (None, 0):
        g.add("WARN", "V4_PARTNER_PHANTOM",
              "Partner after-tax income is non-zero while partner gross is $0",
              f"Likely the $700 LITO phantom (partner_after_tax_income = {p_at}). It must be zeroed.",
              "Zero the partner after-tax income where partner gross is $0.")

    # V5 — years-of-income-to-leave vs dependant status.
    years = _num(inputs.get("years_income_to_leave_family"))
    if years is not None:
        ret = _num(inputs.get("retirement_age"))
        cur = _num(inputs.get("current_age"))
        if years > MAX_PLAUSIBLE_YEARS or (ret is not None and years == ret) or (cur is not None and years == cur):
            g.add("FAIL", "V5_YEARS_IMPLAUSIBLE",
                  "'Years of income to leave your family' is implausible",
                  f"years_income_to_leave_family = {years:g}. This looks like a data-entry slip "
                  f"(e.g. a retirement/current age typed in instead of a count of years).",
                  "Confirm the intended number of years of income replacement and re-run.")
        elif years == 0 and has_any_dependant:
            who = []
            if dependent_children: who.append(f"dependent child(ren) aged {dependent_children}")
            if partner_status == "dependent": who.append("a non-self-supporting partner")
            g.add("CONFIRM", "V5_ZERO_WITH_DEPENDANTS",
                  "Income replacement zeroed for a client WITH dependants (sole-provider trap)",
                  f"years_income_to_leave_family = 0 but the file shows {', '.join(who)}. "
                  f"This zeroes the income-replacement component and can under-insure the family.",
                  "Confirm 0 years is intended for a sole/primary provider, or set the years the family would need income for.")
        elif years >= 2 and not has_any_dependant and not ambiguous:
            g.add("CONFIRM", "V5_POSITIVE_NO_DEPENDANTS",
                  "Income replacement for a client with NO financial dependants",
                  f"years_income_to_leave_family = {years:g} but no dependent child and a self-supporting/absent partner. "
                  f"Income-replacement Life has no dependant to protect → over-insurance risk.",
                  "Confirm a genuine financial dependant exists; if not, size Life on the Capital-Needs (debt + funeral) method, not income replacement.")

    # V6 — income-replacement Life gate (the headline over-insurance).
    life = results.get("life", {}) or {}
    a = life.get("strategy_a_dime", {}) or {}
    # The safer, no-income-replacement figure is the Strategy B (debt + $50k buffer) sum
    # insured — it carries no income-replacement component. Point the adviser at it.
    sb_life = _num(((results.get("strategy_b", {}) or {}).get("life", {}) or {}).get("sum_insured"))
    alt_low = f" The Strategy B (debt + $50k, no income replacement) figure is ${sb_life:,.0f}." if sb_life is not None else ""
    # Skip entirely when Life is out of scope -- the recommended figure is $0 and no
    # over-insurance judgement call is live (the client/adviser already declined Life).
    if a.get("in_scope") is not False and income_replacement_present(life):
        if has_any_dependant:
            pass  # a clear dependant (dependent child or non-self-supporting partner) justifies income replacement
        elif ambiguous:
            g.add("CONFIRM", "V6_LIFE_INCOME_REPL_CONFIRM_DEPENDANT",
                  "Income-replacement Life recommended — confirm a financial dependant",
                  "The Life need includes an income-replacement component and there is no dependent child on file. "
                  "A partner gross of $0 is ambiguous (no partner vs a non-working dependent partner), so dependant "
                  "status must be confirmed." + alt_low,
                  "Confirm a financial dependant (non-self-supporting partner and/or dependent child) relies on the client's income. "
                  "If none, size Life on the debt + funeral figure (the lower method output), not income replacement.")
        else:
            g.add("CONFIRM", "V6_LIFE_OVER_INSURANCE",
                  "Income-replacement Life with NO financial dependant → over-insurance",
                  f"The recommended Life carries income replacement but the file shows no dependent child and "
                  f"a self-supporting/absent partner.{alt_low}",
                  "Either document a specific financial dependant who justifies income-replacement Life, or recommend the Strategy B (debt + $50k) figure.")

    # V7 — IP benefit period must be confirmed (it sets the Strategy A IP structure).
    # NOTE: under the v3.1 single-method model the TPD Strategy A carries income
    # replacement to retirement REGARDLESS of the IP benefit period (the calculator
    # no longer zeroes it when IP runs to age 65), so the old
    # V7_TPD_INCOME_NOT_ZEROED / V7_TPD_INCOME_MISSING checks no longer apply.
    tpd = results.get("tpd", {}) or {}
    an = tpd.get("strategy_a_needs", {}) or {}
    # Check inputs.ip_benefit_period (the KYC-extraction confirmation status) FIRST,
    # not the sheet-derived tpd.ip_benefit_period -- the calculator's B46 cell always
    # carries a baked-in default (65) even when nothing was ever confirmed, so the
    # sheet-derived text is never actually blank and previously masked this check
    # entirely (found 2026-09-22 on a real client: inputs.ip_benefit_period was
    # literally "NOT CONFIRMED" but the sheet still showed "To age 65" from the
    # template default, so this CONFIRM never fired for any client).
    ibp_confirmed = (inputs.get("ip_benefit_period") or "").strip()
    ibp = ibp_confirmed or (tpd.get("ip_benefit_period") or "").strip()
    ibp_l = ibp_confirmed.lower()
    if ibp_l in ("", "not confirmed"):
        g.add("CONFIRM", "V7_IP_PERIOD_UNCONFIRMED",
              "IP benefit period not confirmed",
              f"inputs.ip_benefit_period = {ibp_confirmed or '(blank)'!r}; the calculator is showing "
              f"{tpd.get('ip_benefit_period')!r} from its own template default, not a confirmed figure. "
              f"The Strategy A IP structure (waiting/benefit period) depends on it and must not be assumed.",
              "Confirm the IP benefit period from the KYC/adviser, then re-run (see the A4 guard in SKILL.md).")

    # V8 — arithmetic self-consistency (a corrupted cell or manual override won't tie).
    # Skipped when the cover is out of scope: cover_required is deliberately forced to
    # 0 there while the underlying DIME/needs components stay populated (for audit
    # visibility), so the raw components never tie to $0 and would otherwise false-fire.
    def _tie(block, label, comps, subtotal_key="subtotal", cover_key="cover_required", less_key="less_existing"):
        if not block or block.get("in_scope") is False:
            return
        comp_sum = sum((_num(block.get(c)) or 0) for c in comps)
        sub = _num(block.get(subtotal_key))
        if sub is not None and abs(comp_sum - sub) > 1.5:
            g.add("WARN", "V8_SUBTOTAL_MISMATCH",
                  f"{label}: components do not sum to the subtotal",
                  f"components ({', '.join(comps)}) = {comp_sum:,.0f} vs {subtotal_key} = {sub:,.0f}.",
                  "Check the calculator for a corrupted cell, double-counted line, or manual override.")
        cov = _num(block.get(cover_key)); less = _num(block.get(less_key))
        if sub is not None and cov is not None and less is not None:
            # Strategy A is floored at $0 on the sheet (MAX(0, subtotal - less)) --
            # a client whose assets exceed their need legitimately nets negative
            # here, and cover_required is correctly 0, not the negative raw value.
            # Found 2026-09-16 on the Strategy C self-insurance scenario, where
            # this floor is common (asset-rich, low-debt clients).
            expected = max(0.0, sub - less)
            if abs(expected - cov) > 1.5:
                g.add("WARN", "V8_COVER_MISMATCH",
                      f"{label}: subtotal − existing ≠ cover required",
                      f"MAX(0, {sub:,.0f} − {less:,.0f}) = {expected:,.0f} vs {cover_key} = {cov:,.0f}.",
                      "Reconcile the Strategy A arithmetic in the calculator.")

    _tie(life.get("strategy_a_dime"), "Life Strategy A (DIME)",
         ["d_debts", "i_income", "m_mortgage", "e_expenses", "funeral_expenses"])

    # V9 — strategy_a.life_recommended must equal the Strategy A DIME cover required.
    sa = results.get("strategy_a", {}) or {}
    life_rec = _num(sa.get("life_recommended"))
    a_cover = _num(a.get("cover_required"))
    # Linked TPD cannot exceed Life: Life is lifted to the TPD need when that is higher.
    tpd_a_cover = _num(((results.get("tpd", {}) or {}).get("strategy_a_needs", {}) or {}).get("cover_required"))
    if (a_cover is not None and tpd_a_cover is not None
            and sa.get("life_in_scope", True) is not False and sa.get("tpd_in_scope", True) is not False):
        a_cover = max(a_cover, tpd_a_cover)
    if life_rec is not None and a_cover is not None and abs(life_rec - a_cover) > 1.5:
        g.add("WARN", "V9_LIFE_REC_MISMATCH",
              "Recommended Life doesn't match the Strategy A DIME cover",
              f"strategy_a.life_recommended = {life_rec:,.0f}; strategy_a_dime.cover_required = {a_cover:,.0f}.",
              "Confirm the recommended Life figure.")

    # V10 — Strategy B below total debts, for Life or TPD (skip a cover that's out
    # of scope — a declined cover legitimately reports $0, not a breach).
    # DECIDED 2026-09-17 (Tom): the live calculator's Strategy A/B Sum Insured
    # formulas were deliberately changed to a plain SUM with no floor at total
    # debts and no floor at $0 -- this is now documented, intentional behaviour,
    # not a defect (Appendix 8 and the Summary tab's "never falls below total
    # client debts" wording have been updated to drop that claim). This is a
    # CONFIRM, not a FAIL: the adviser should know Strategy B didn't clear debts
    # for this client and should factor that into how it's presented, but the
    # figure itself is not wrong.
    sb = results.get("strategy_b", {}) or {}
    total_debts = _num(sb.get("total_debts"))
    life_in_scope = sa.get("life_in_scope", True)
    tpd_in_scope  = sa.get("tpd_in_scope", True)
    for cover_key, label, in_scope in (("life", "Life", life_in_scope), ("tpd", "TPD", tpd_in_scope)):
        sb_sum = _num((sb.get(cover_key, {}) or {}).get("sum_insured"))
        if not in_scope or sb_sum is None:
            continue
        if sb_sum < -0.5:
            g.add("CONFIRM", "V10_STRATEGY_B_NEGATIVE",
                  f"Strategy B {label} sum insured is negative",
                  f"strategy_b.{cover_key}.sum_insured = {sb_sum:,.0f}. The calculator has no "
                  f"floor at $0 for this asset-rich client.",
                  f"A negative figure cannot be presented as a Strategy B recommendation -- "
                  f"present it as $0 / no cover needed under Strategy B, and confirm that framing "
                  f"with the adviser before the SOA is finalised.")
        elif total_debts is not None and sb_sum + 1.5 < total_debts:
            g.add("CONFIRM", "V10_STRATEGY_B_BELOW_DEBTS",
                  f"Strategy B {label} (${sb_sum:,.0f}) is below total debts (${total_debts:,.0f})",
                  f"strategy_b.{cover_key}.sum_insured = {sb_sum:,.0f} < total_debts = {total_debts:,.0f}. "
                  f"Since 2026-09-17, Strategy B is no longer guaranteed to clear the client's "
                  f"debts in full for an asset-rich client (deliberate change, not a defect).",
                  f"Confirm the adviser is aware Strategy B would leave a debt shortfall for this "
                  f"client and disclose it in the SOA per the existing gap-disclosure requirement.")

    # V15 — Strategy A sum insured is negative. Since the plain-SUM formula change
    # (2026-09-17) has no floor at $0, an asset/cover-rich client can produce a
    # negative figure here too -- still worth a flag even though the underlying
    # no-floor behaviour is now a documented, intentional design choice.
    for key, label in (("life_recommended", "Life"), ("tpd_recommended", "TPD")):
        amount = _num(sa.get(key))
        scope_key = key.replace("recommended", "in_scope")
        if amount is not None and amount < -0.5 and sa.get(scope_key, True) is not False:
            g.add("CONFIRM", "V15_STRATEGY_A_NEGATIVE",
                  f"{label}: Strategy A sum insured is negative (${amount:,.0f})",
                  f"{label} Strategy A came out below zero -- the calculator has no floor at $0 "
                  f"for this client.",
                  "Present this as $0 / no additional cover needed, and confirm that framing with "
                  "the adviser before the SOA is finalised.")

    # V11 — a KYC-documented target/cap was recorded for Life or TPD. The gate cannot
    # judge whether Strategy A should adopt it (that's a best-interests decision for
    # the adviser — see the Finley Fenwick case: a "$500,000" ask was debt-clearance
    # reasoning, not automatically the final sum insured) — it only guarantees the
    # note surfaces and isn't silently lost. Best-effort extracts a dollar figure
    # from the note to show the adviser the gap at a glance; if none is found the
    # raw note is still surfaced.
    # (k|m)? requires a lookahead ensuring it isn't just the start of an ordinary word --
    # found 2026-09-16 on Graham Milne: "the $135,000 mortgage" was parsed as
    # $135,000 x 1,000,000 ($135 BILLION) because "mortgage" starts with "m". Same
    # trap for "$50,000 kids fund" -> misread as $50,000,000 via "kids"' leading "k".
    # A genuine suffix ("$135k", "$1.2m") is never followed immediately by another letter.
    _dollar_re = re.compile(r"\$?\s?([\d][\d,]{2,})(?:\.\d+)?(?:\s?(k|m)(?![a-zA-Z]))?", re.IGNORECASE)
    # A $-prefixed variant, tried FIRST -- found 2026-09-16 on David Iacobucci: the
    # permissive \$? (optional) let the regex latch onto an unrelated bare number
    # earlier in the note ("Certificate of Currency (16/09/2026, ..." parsed the
    # date as $2,026) instead of the real "$1,718,657" figure appearing later.
    # Every real documented-target note actually written by this pipeline includes
    # a genuine $ sign, so require one whenever the note has one at all; only fall
    # back to the permissive bare-number match if no $ appears anywhere in the note.
    _dollar_re_strict = re.compile(r"\$\s?([\d][\d,]{2,})(?:\.\d+)?(?:\s?(k|m)(?![a-zA-Z]))?", re.IGNORECASE)
    def _extract_dollar(note):
        if not note or not isinstance(note, str):
            return None
        m = _dollar_re_strict.search(note) or _dollar_re.search(note.replace(",", ","))
        if not m:
            return None
        try:
            val = float(m.group(1).replace(",", ""))
        except ValueError:
            return None
        suffix = (m.group(2) or "").lower()
        if suffix == "k":
            val *= 1_000
        elif suffix == "m":
            val *= 1_000_000
        return val

    for cover, block_path, rec_key in (
        ("Life", life.get("strategy_a_dime", {}) or {}, "life_recommended"),
        ("TPD",  tpd.get("strategy_a_needs", {}) or {}, "tpd_recommended"),
    ):
        note = block_path.get("documented_target_note")
        if not note or not isinstance(note, str) or not note.strip():
            continue
        rec = _num(sa.get(rec_key))
        target = _extract_dollar(note)
        if target is not None and rec is not None:
            diff_pct = abs(rec - target) / target * 100 if target > 0 else None
            g.add("CONFIRM", "V11_DOCUMENTED_TARGET",
                  f"{cover}: a client-documented target figure was recorded",
                  f"Note on file: {note!r}. Extracted target ≈ ${target:,.0f} vs "
                  f"strategy_a.{rec_key} = ${rec:,.0f}"
                  + (f" ({diff_pct:.0f}% apart)." if diff_pct is not None else "."),
                  "Confirm with the adviser which figure to present — the calculator's "
                  "Strategy A formula, the documented client figure, or Strategy B — "
                  "before this goes into the SOA.")
        else:
            g.add("CONFIRM", "V11_DOCUMENTED_TARGET",
                  f"{cover}: a client-documented note was recorded but no dollar figure could be parsed from it",
                  f"Note on file: {note!r}.",
                  "Read the note and confirm whether it should change the Strategy A recommendation.")

    # V12 — mechanical consistency: an out-of-scope cover must report $0, never a
    # residual dollar figure (a corrupted cell or a scope toggle that didn't reach
    # the formula would otherwise silently slip a real recommendation through).
    for cover, in_scope_key, rec_key in (
        ("Life", "life_in_scope", "life_recommended"),
        ("TPD", "tpd_in_scope", "tpd_recommended"),
        ("IP", "ip_in_scope", "ip_monthly_gross"),
    ):
        if sa.get(in_scope_key) is False:
            rec = _num(sa.get(rec_key))
            if rec is not None and rec != 0:
                g.add("FAIL", "V12_SCOPE_INCONSISTENT",
                      f"{cover} is marked out of scope but still carries a recommended figure",
                      f"strategy_a.{in_scope_key} = False but strategy_a.{rec_key} = {rec:,.0f}.",
                      "The out-of-scope toggle did not reach the calculator formula — "
                      "check the Fact Finder scope cell and re-run before using this figure.")

    # V13 — TPD's income-replacement-years override must not silently diverge from
    # Life's. Both draw on the same underlying fact (years of income the client's
    # dependants would need replaced) — TPD has no independent basis for a
    # different period unless the paraplanner has a specific documented reason.
    # Without this check, TPD silently falls back to the calculator's raw
    # Years-to-Retirement multiplier even when Life was correctly zeroed for "no
    # dependants" — the same over-insurance defect class fixed for Life by the
    # 2026-09-14 v3.1 DIME fix (Casey Carrow, Devon Dunmore). Now guarded for TPD
    # by this V13 check plus the extract_ff_inputs.py default (found 2026-09-15
    # while running Harper Hartley — TPD came back at $5,076,224 before either
    # existed).
    # Skip when either cover is out of scope (no live recommendation to protect).
    if a.get("in_scope") is not False and an.get("in_scope") is not False:
        life_years = _num(a.get("income_replacement_years_override"))
        tpd_years = _num(an.get("income_replacement_years_override"))
        if life_years is not None and tpd_years is None:
            g.add("CONFIRM", "V13_TPD_LIFE_YEARS_MISMATCH",
                  "TPD income-replacement period not set while Life's is",
                  f"Life's income-replacement-years override = {life_years:g}, but TPD has none set — "
                  f"TPD's Strategy A figure used the calculator's raw Years-to-Retirement multiplier instead.",
                  "Confirm TPD's income-replacement period should genuinely differ from Life's; "
                  "if not, set tpd_income_replacement_years to match (see inscalc/SKILL.md).")
        elif life_years is not None and tpd_years is not None and abs(life_years - tpd_years) > 0.5:
            g.add("CONFIRM", "V13_TPD_LIFE_YEARS_MISMATCH",
                  "TPD and Life income-replacement periods differ",
                  f"Life = {life_years:g} years vs TPD = {tpd_years:g} years.",
                  "Confirm this deliberate difference is correct for this client before finalising the SOA.")

    # V14 — Strategy C (Self-Insurance Alternative) triggered: Strategy A has come
    # down to or below Strategy B for an asset-rich, low-debt client -- Strategy B's
    # $50k buffer has been eroded to bare debts by its asset offset, leaving nothing
    # meaningful to actually present. Surface Strategy C (debts + $50k, ignoring
    # super/assets entirely) as the figure worth considering instead of Strategy B.
    for cover, block in (("Life", life.get("strategy_c_self_insurance")),
                         ("TPD", tpd.get("strategy_c_self_insurance"))):
        if block and block.get("triggered"):
            c_cover = _num(block.get("cover_required"))
            g.add("CONFIRM", "V14_SELF_INSURANCE_SCENARIO",
                  f"{cover}: Strategy A is at or below Strategy B — self-insurance scenario",
                  f"The client's own assets are large enough that Strategy A no longer exceeds "
                  f"Strategy B, which has in turn been reduced to bare total debts by its own "
                  f"asset offset. Strategy C (debts + $50,000 buffer, ignoring super/other "
                  f"assets) = ${c_cover:,.0f} — a more meaningful figure to present than "
                  f"Strategy B's eroded amount.",
                  "Consider presenting Strategy C instead of Strategy B for this client, "
                  "framed as a self-insurance alternative: Strategy A represents the "
                  "comprehensive need if the client had no other assets to draw on, and the "
                  "client's own assets are being relied on to self-fund the difference.")

    return g


def render(g):
    lines = [f"inscalc integrity gate: {g.status}", "=" * 40]
    if not g.flags:
        lines.append("No integrity issues detected.")
    order = {"FAIL": 0, "CONFIRM": 1, "WARN": 2}
    for f in sorted(g.flags, key=lambda x: order.get(x["severity"], 9)):
        lines.append(f"[{f['severity']}] {f['code']} — {f['title']}")
        lines.append(f"    {f['detail']}")
        if f["adviser_action"]:
            lines.append(f"    → {f['adviser_action']}")
    return "\n".join(lines)


# severity map: gate uses FAIL/CONFIRM/WARN; changelog uses critical/material/minor/info
_GATE_TO_CHANGELOG_SEV = {"FAIL": "critical", "CONFIRM": "material", "WARN": "minor"}


def _log_to_changelog(client_folder, trigger, g, results_path):
    """Append the gate result to the client's per-client changelog (best-effort;
    a changelog write failure never blocks the gate or soatool)."""
    try:
        import os as _os
        here = _os.path.dirname(_os.path.abspath(__file__))
        if here not in sys.path:
            sys.path.insert(0, here)
        import changelog as _cl

        flags = []
        for f in g.flags:
            flags.append({
                "severity":          _GATE_TO_CHANGELOG_SEV.get(f["severity"], "minor"),
                "field":             f.get("code", ""),
                "issue":             f["title"] + " — " + f["detail"],
                # FAIL/CONFIRM flags are unresolved at gate time (need adviser action);
                # WARN flags are deferred (worth a look, not blocking).
                "resolution":        "unresolved" if f["severity"] in ("FAIL", "CONFIRM") else "deferred",
                "resolved_by":       "unresolved",
                "resolution_detail": f.get("adviser_action", ""),
            })

        gate_status = g.status.lower()   # PASS/WARN → completed; FAIL → failed
        run_status = "failed" if g.status == "FAIL" else "completed"

        entry = {
            "skill":   "inscalc-gate",
            "trigger": trigger,
            "status":  run_status,
            "outputs": [results_path],
            "flags":   flags,
            "notes":   f"integrity gate: {g.status} ({len(g.flags)} flag(s))",
        }
        _cl.append_entry(client_folder, entry)
    except Exception as exc:
        print(f"WARNING: changelog write failed (non-fatal): {exc}", file=sys.stderr)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("results", help="path to <client>_inscalc_results.json")
    ap.add_argument("--ff-inputs", help="optional path to <client>_ff_inputs.json (for Excel-error scan)")
    ap.add_argument("--write", action="store_true", help="merge a 'validation' block back into the results JSON")
    ap.add_argument("--client-folder", default=None,
                    help="Client Brightly root folder path — if supplied, gate result is appended to "
                         "[ClientFolder]/Brightly/changelog.json (best-effort, non-fatal)")
    ap.add_argument("--trigger", default="inscalc integrity gate",
                    help="Short description of what triggered this run (written to changelog)")
    args = ap.parse_args()

    try:  # make unicode-safe on a non-UTF-8 console (e.g. Windows cp1252)
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

    results = json.load(io.open(args.results, encoding="utf-8"))
    ff_inputs = json.load(io.open(args.ff_inputs, encoding="utf-8")) if args.ff_inputs else None

    g = check(results, ff_inputs)
    print(render(g))

    if args.write:
        results["validation"] = {"status": g.status, "flags": g.flags}
        io.open(args.results, "w", encoding="utf-8").write(json.dumps(results, indent=2, ensure_ascii=False))
        print(f"\nWrote validation block ({g.status}) into {args.results}")

    if args.client_folder:
        _log_to_changelog(args.client_folder, args.trigger, g, args.results)

    sys.exit(2 if g.status == "FAIL" else 0)


if __name__ == "__main__":
    main()
