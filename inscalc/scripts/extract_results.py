#!/usr/bin/env python3
"""
extract_results.py — inscalc Step 4
Reads a recalculated Insurance Needs Calculator and extracts cover
recommendations from all four tabs (Life, TPD, IP, Trauma).

Uses python-calamine to read cached formula values from the recalculated file.
Falls back to Appendix A direct calculation if calamine is unavailable or
formula values are missing (i.e. LibreOffice recalculation was not performed).

Usage:
    python3 extract_results.py <path_to_calculator.xlsx> <output_json_path>
"""

import sys
import json
import os
import re
import glob
import datetime
import math

# Try calamine first (reads cached values), fall back to openpyxl data_only
try:
    from python_calamine import CalamineWorkbook
    USE_CALAMINE = True
except ImportError:
    USE_CALAMINE = False
    try:
        import openpyxl
    except ImportError:
        sys.exit("Missing dependency: pip3 install python-calamine openpyxl")


def safe_num(val):
    try:
        v = float(str(val).replace(",", "").replace("$", "").strip())
        return 0.0 if math.isnan(v) else v
    except Exception:
        return 0.0


def load_sheets(xlsx_path):
    """Return dict of {sheet_name: [[row values]]}."""
    if USE_CALAMINE:
        wb = CalamineWorkbook.from_path(xlsx_path)
        sheets = {}
        for name in wb.sheet_names:
            ws = wb.get_sheet_by_name(name)
            sheets[name] = ws.to_python()
        return sheets
    else:
        # openpyxl data_only — works only if file was opened+saved by Excel or LibreOffice
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        sheets = {}
        for name in wb.sheetnames:
            ws = wb[name]
            rows = []
            for row in ws.iter_rows(values_only=True):
                rows.append(list(row))
            sheets[name] = rows
        return sheets


def find_sheet(sheets, fragment):
    """Return (name, rows) for the first sheet whose name contains fragment."""
    for name, rows in sheets.items():
        if fragment.lower() in name.lower():
            return name, rows
    return None, None


def cell(rows, row_0idx, col_0idx):
    """Safe cell access (0-indexed)."""
    try:
        return rows[row_0idx][col_0idx]
    except (IndexError, TypeError):
        return None


# ── Appendix A direct calculations (fallback when LibreOffice not available) ─

def calc_at(gross):
    """ATO 2025-26 tax + LITO. Returns after-tax income."""
    gross = float(gross)
    if gross <= 18200:    tax = 0
    elif gross <= 45000:  tax = (gross - 18200) * 0.15
    elif gross <= 135000: tax = 4020 + (gross - 45000) * 0.30
    elif gross <= 190000: tax = 31020 + (gross - 135000) * 0.37
    else:                 tax = 51370 + (gross - 190000) * 0.45
    if gross <= 37500:    lito = 700
    elif gross <= 45000:  lito = 700 - (gross - 37500) * 0.05
    elif gross <= 66667:  lito = 325 - (gross - 45000) * 0.015
    else:                 lito = 0
    return max(0, round(gross - max(0, tax - lito), 2))


def child_cost_to_21(current_age):
    if current_age is None or current_age <= 0 or current_age >= 21:
        return 0
    total = 0
    for age in range(int(current_age), 21):
        if age <= 4:    total += 15000
        elif age <= 12: total += 12000
        elif age <= 17: total += 13500
        else:           total += 8000
    return total


IP_DISCLOSURE_90DAY = (
    "No benefit is paid for the first 90 days of a claim. The client must self-fund "
    "this period from sick leave, annual leave and savings — approximately three months "
    "of living expenses. If the client could not sustain 90 days without income, a "
    "shorter waiting period should be considered."
)
IP_DISCLOSURE_2YEAR = (
    "Payments stop after 2 years even if the client is still unable to work. This is a "
    "deliberate affordability trade-off — it reduces the premium materially but does not "
    "provide income replacement beyond 2 years in the event of a long-term or permanent "
    "disability."
)


def marginal_rate(annual_gross):
    if annual_gross <= 45000:      return 0.15
    elif annual_gross <= 135000:   return 0.30
    elif annual_gross <= 190000:   return 0.37
    else:                          return 0.45


# Standard IP waiting periods insurers actually issue (calendar days → label).
# A policy cannot be written at an arbitrary wait like "40 days"; it must be one
# of these. Ordered ascending.
_STANDARD_WAITS = [(30, "30 days"), (60, "60 days"), (90, "90 days"),
                   (180, "6 months"), (365, "1 year"), (730, "2 years")]


def _waiting_to_days(raw):
    """Parse a raw waiting-period value ('40 days', '6 months', 56, '2 years')
    to a number of calendar days, or None if it can't be parsed."""
    import re
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip().lower()
    m = re.search(r"[\d,.]+", s)
    if not m:
        return None
    n = float(m.group(0).replace(",", ""))
    if "year" in s:
        return n * 365
    if "month" in s:
        return n * 30
    if "week" in s:
        return n * 7
    return n  # already days


def snap_waiting_period(raw, floor="30 days", business_days=False):
    """Snap a raw waiting period to the NEAREST standard insurer option (a tie
    goes to the shorter wait, so a client is never pushed further into a gap
    than necessary). Floored at `floor` (default 30 days: the shortest
    commonly-issued wait) when the figure is below every standard option. The
    calculator's raw sick-leave figure (e.g. '40 days') is not a selectable
    policy option, so it must be snapped before it reaches a quote or the SOA.

    `business_days=True` when the figure is accrued sick/annual leave, which is
    counted in WORKING days (5 per week), whereas insurer waiting periods are
    CALENDAR days: 40 working days = 8 weeks = 56 calendar days → nearest
    standard option 60 days.

    Nearest, not "at or below" (changed 2026-11-05): rounding down sent 8 weeks of
    leave to a 30-day wait, paying for ~4 weeks of IP the client's own sick
    leave already covers. Nearest can leave a short self-funded gap (56 → 60 is
    4 days) — never more than half the distance to the next option."""
    days = _waiting_to_days(raw)
    if days is None:
        return str(raw or "")
    if business_days:
        days = days * 7.0 / 5.0  # working days of leave → calendar days covered
    if days < _STANDARD_WAITS[0][0]:
        return floor
    # min() keeps the first of equal distances; the list is ascending, so a tie
    # resolves to the shorter wait.
    return min(_STANDARD_WAITS, key=lambda opt: abs(opt[0] - days))[1]


def describe_sick_leave_wait(working_days):
    """The working shown to paraplanners, e.g. '40 sick days = 8 weeks = 56
    calendar days → nearest standard waiting period: 60 days'. Returns '' when
    there is no usable sick-leave figure."""
    days = _waiting_to_days(working_days)
    if days is None:
        return ""
    weeks = days / 5.0
    return (f"{days:g} sick days = {weeks:g} weeks = {days * 7.0 / 5.0:.0f} calendar days "
            f"→ nearest standard waiting period: "
            f"{snap_waiting_period(days, business_days=True)}")


def _gap_pct(gap, need):
    return round(gap / need * 100, 1) if need and need > 0 else 0


def build_strategy_ab(life_a, tpd_a, trauma_a, ip_monthly_gross, ip_wait_a, ip_period_a,
                      life_b, tpd_b, total_debts, trauma_deferred=True,
                      life_in_scope=True, tpd_in_scope=True, ip_in_scope=True):
    """Assemble the strategy_a / strategy_b blocks from the recommended figures.

    life_b / tpd_b are the price-sensitive sums insured (read from the calculator's
    Strategy B column, or computed as the plain debt-plus-buffer sum in the fallback —
    no floor, matching the live template). Trauma is deferred under Strategy B by default.

    *_in_scope=False means the client/adviser has taken this cover OUT of the advice
    scope entirely (e.g. "no dependants", "insurance declined") — distinct from
    Strategy B's Trauma "Deferred" (in scope, but not funded under the cheaper
    strategy). An out-of-scope cover reports $0 with an explicit status rather than
    a computed dollar recommendation, on both Strategy A and Strategy B.
    """
    if not life_in_scope:
        life_a, life_b = 0, 0
    if not tpd_in_scope:
        tpd_a, tpd_b = 0, 0
    if not ip_in_scope:
        ip_monthly_gross = 0

    # Linked TPD cannot exceed Life: when the TPD need is higher, Life is lifted to
    # match so both can sit on one linked policy (2026-10-19). The assessed Life need
    # and the uplift are kept separately so the SOA can say why Life is higher.
    life_assessed, life_uplift = round(life_a), 0
    life_b_assessed, life_b_uplift = round(life_b), 0
    if life_in_scope and tpd_in_scope:
        if round(tpd_a) > round(life_a):
            life_uplift = round(tpd_a) - round(life_a)
            life_a = tpd_a
        if round(tpd_b) > round(life_b):
            life_b_uplift = round(tpd_b) - round(life_b)
            life_b = tpd_b

    trauma_b = 0
    life_gap   = max(0, round(life_a - life_b)) if life_in_scope else 0
    tpd_gap    = max(0, round(tpd_a - tpd_b)) if tpd_in_scope else 0
    trauma_gap = round(trauma_a) if trauma_deferred else 0

    strategy_a = {
        "life_in_scope":     life_in_scope,
        "life_recommended":  round(life_a),
        "life_assessed_need": life_assessed,
        "life_linked_uplift_to_tpd": life_uplift,
        "tpd_in_scope":      tpd_in_scope,
        "tpd_recommended":   round(tpd_a),
        "ip_in_scope":       ip_in_scope,
        "ip_monthly_gross":  round(ip_monthly_gross),
        "ip_waiting_period": ip_wait_a,
        "ip_benefit_period": ip_period_a,
        "trauma_recommended": round(trauma_a),
    }

    strategy_b = {
        "basis": ("Price-Sensitive Alternative — debt-plus-buffer lean default. Not the "
                  "recommended strategy. Always shown alongside Strategy A so the adviser "
                  "and client can compare full cover against the affordable alternative."),
        "total_debts": round(total_debts),
        "life": {
            "sum_insured": round(life_b),
            "assessed_need": life_b_assessed,
            "linked_uplift_to_tpd": life_b_uplift,
            "structure": "Standalone" if not life_b_uplift else "Lifted to match the linked TPD sum insured",
            "basis": "Total debts + $50,000 end-of-life buffer, less existing assets (incl. super) and existing cover (not floored at total debts — may leave a residual debt shortfall for an asset-rich client, disclosed via the gap)",
            "debt_clearing_floor": round(total_debts),
            "gap_vs_strategy_a": life_gap,
            "gap_pct_of_need": _gap_pct(life_gap, life_a),
            "status": "Out of scope" if not life_in_scope else ("Partial" if life_gap > 0 else "Covered"),
        },
        "tpd": {
            "sum_insured": round(tpd_b),
            "structure": "Linked to Life (TPD claim reduces Life sum insured)",
            "basis": "Total debts + $50,000 change-of-life buffer, less existing assets (incl. super) and existing cover (not floored at total debts — may leave a residual debt shortfall for an asset-rich client, disclosed via the gap)",
            "gap_vs_strategy_a": tpd_gap,
            "gap_pct_of_need": _gap_pct(tpd_gap, tpd_a),
            "status": "Out of scope" if not tpd_in_scope else ("Partial" if tpd_gap > 0 else "Covered"),
        },
        "ip": {
            "monthly_benefit_gross": round(ip_monthly_gross),
            "waiting_period": "90 days",
            "benefit_period": "2 years",
            "gap_vs_strategy_a": 0,
            "gap_pct_of_need": 0,
            "status": "Out of scope" if not ip_in_scope else
                      "Covered — same benefit amount, reduced structural protection (see disclosures)",
            "self_insurance_disclosures": {
                "waiting_period": IP_DISCLOSURE_90DAY,
                "benefit_period": IP_DISCLOSURE_2YEAR,
            },
        },
        "trauma": {
            "sum_insured": trauma_b,
            "status": "Deferred" if trauma_deferred else "Covered",
            "gap_vs_strategy_a": trauma_gap,
            "gap_pct_of_need": _gap_pct(trauma_gap, trauma_a),
        },
        "shortfall_table": [
            {"cover": "Life",   "strategy_a_need": round(life_a),   "strategy_b_amount": round(life_b),
             "gap": life_gap,   "gap_pct": _gap_pct(life_gap, life_a),
             "status": "Out of scope" if not life_in_scope else ("Partial" if life_gap > 0 else "Covered")},
            {"cover": "TPD",    "strategy_a_need": round(tpd_a),    "strategy_b_amount": round(tpd_b),
             "gap": tpd_gap,    "gap_pct": _gap_pct(tpd_gap, tpd_a),
             "status": "Out of scope" if not tpd_in_scope else ("Partial — linked structure" if tpd_gap > 0 else "Covered")},
            {"cover": "IP",     "strategy_a_need": round(ip_monthly_gross), "strategy_b_amount": round(ip_monthly_gross),
             "gap": 0, "gap_pct": 0,
             "status": "Out of scope" if not ip_in_scope else "Covered — 90-day wait / 2-year benefit (see disclosures)"},
            {"cover": "Trauma", "strategy_a_need": round(trauma_a), "strategy_b_amount": trauma_b,
             "gap": trauma_gap, "gap_pct": _gap_pct(trauma_gap, trauma_a),
             "status": "Deferred" if trauma_deferred else "Covered"},
        ],
        "compliance_notes": {
            "recommendation": ("Strategy A (Top Cover) is the recommended strategy. Strategy B "
                               "is an alternative for clients who state premium cost is a binding "
                               "constraint — it is not a recommendation in its own right without "
                               "the adviser capturing the client's affordability objective in the "
                               "scope of advice."),
            "gap_disclosure_required": ("All shortfalls versus the Strategy A need floor must be "
                                        "disclosed to the client and the client's acknowledgement "
                                        "captured on file before Strategy B is recommended."),
            "premium_estimates": "ILLUSTRATIVE ONLY — not a rating engine. Real insurer quotes required before client presentation.",
            "best_interests_evidence": ("Strategy A must always be presented alongside Strategy B. "
                                        "Showing both strategies is the best-interests evidence that "
                                        "the comprehensive option was considered."),
        },
    }
    return strategy_a, strategy_b


def direct_calculate(inputs):
    """Appendix A fallback — compute Strategy A + Strategy B from inputs dict.

    Single-method model (v3.5, post the 2026-09-17 Fact-Finder restructure):
    Life = DIME + $25k funeral, TPD = needs checklist, Trauma = recovery cost,
    IP = 70% gross. Strategy B = debt + $50k buffer.

    Mortgage now lives in the Fact Finder Expenses section (not Debts) and is
    added back explicitly on both Life and TPD; income replacement uses a flat
    per-client years figure (default 5, Tom's call — no more years-to-retirement
    PV/multiple, which produced million-dollar Life figures for younger clients).

    KNOWN APPROXIMATION: the live calculator's asset offsets now differ by cover
    (Life: Cash/Offset + Super; TPD: Cash/Offset + Investments + Other, excl.
    Super), but extract_ff_inputs.py's schema only exposes a single combined
    "liquid_savings" bucket (Cash + Investments + Other) rather than Cash alone.
    This fallback approximates Life's offset as liquid_savings + super_dep,
    which double-counts Investments/Other that the live sheet would exclude from
    Life. Only affects the --allow-appendix-a fallback path (LibreOffice-recalc
    values from the live sheet are unaffected). Flag to Tom/user if this fallback
    path is ever used enough in practice to warrant splitting the input schema.
    """
    gross        = inputs.get("annual_gross_income", 0)
    p_gross      = inputs.get("partner_gross_income", 0)
    mortgage     = inputs.get("outstanding_mortgage", 0)
    other_debts  = inputs.get("other_debts", 0)
    super_dep    = inputs.get("super_available_to_dependants", 0)
    liquid       = inputs.get("liquid_savings", 0)
    children     = [a for a in inputs.get("children_ages", []) if isinstance(a, int) and a > 0]
    life_ret     = inputs.get("existing_life_cover", 0)
    tpd_in       = inputs.get("existing_tpd_inside_super", 0)
    tpd_out      = inputs.get("existing_tpd_outside_super", 0)
    ip_monthly   = inputs.get("existing_ip_monthly", 0)
    sick_weeks   = inputs.get("weeks_sick_leave", 0)
    trauma_exist = inputs.get("existing_trauma_cover", 0)
    ip_period    = inputs.get("ip_benefit_period", "To age 65")
    life_in_scope = inputs.get("life_in_scope", True)
    tpd_in_scope  = inputs.get("tpd_in_scope", True)
    ip_in_scope   = inputs.get("ip_in_scope", True)
    income_replacement_years_default = inputs.get("income_replacement_years", 5)
    life_years_override = inputs.get("life_income_replacement_years")
    tpd_years_override   = inputs.get("tpd_income_replacement_years")

    total_debts = mortgage + other_debts
    client_at = calc_at(gross)
    child_raising_total = sum(child_cost_to_21(a) for a in children)

    # Life — Strategy A (DIME). D = non-mortgage debts (other_debts already
    # excludes the mortgage); M carries the mortgage separately -- D+M must never
    # both include it (the pre-v3.5 template had this exact double-count bug).
    # Income replacement is a flat years x gross multiple (no PV/years-to-retire —
    # Tom's fix; the old years-to-retirement multiple produced million-dollar
    # figures for younger clients). Funeral/End-of-Life is now its own $25k line.
    life_years = life_years_override if life_years_override is not None else income_replacement_years_default
    i_income = gross * life_years
    funeral = 25000
    e_expenses = child_raising_total
    dime_subtotal = other_debts + i_income + mortgage + e_expenses + funeral
    less_life = life_ret + super_dep + liquid  # see KNOWN APPROXIMATION above
    life_a = round(dime_subtotal - less_life)

    # TPD — Strategy A (needs checklist). Income replacement uses the same flat
    # per-client years default as Life (overridable independently via
    # tpd_income_replacement_years). Home Modifications/Equipment is $30,000
    # (matches the live TPD!B6 cell, not $40,000).
    tpd_years = tpd_years_override if tpd_years_override is not None else income_replacement_years_default
    income_component = gross * tpd_years
    tpd_a = round(total_debts + income_component + 50000 + 30000
                  - tpd_in - tpd_out - liquid)

    # IP — Strategy A
    monthly_gross = gross / 12
    benefit_70 = monthly_gross * 0.70
    marginal = marginal_rate(gross)
    after_tax_benefit = benefit_70 * (1 - marginal)
    recommended_benefit = max(0, benefit_70 - ip_monthly)

    # Weeks of sick leave → calendar days → nearest standard insurer waiting period.
    waiting = snap_waiting_period(f"{sick_weeks * 7:.0f} days")

    # Trauma — Strategy A (recovery cost)
    recovery_months = 6
    living_expenses_recovery = (client_at / 12) * recovery_months
    trauma_a = max(0, round(65000 + 15000 + living_expenses_recovery
                             + 40000 + 100000 - liquid - trauma_exist))

    # Strategy B — debt + $50k buffer, less assets and existing cover. NO debt-clearing
    # floor: this mirrors the live v3.6 template, whose Strategy B sum insured is a plain
    # SUM (Life!C13 = SUM(C3:C10), TPD!C12 = SUM(C3:C9)) — confirmed as intended by Tom
    # (2026-09-18) after the earlier floor divergence. For an asset-rich client this can
    # come in below total debts; validate_inscalc.py's V10 CONFIRMs that per client so the
    # adviser discloses the residual debt shortfall, rather than the figure being silently
    # floored back up here (which used to make this fallback disagree with the live sheet).
    life_b = total_debts + 50000 - life_ret - super_dep - liquid
    tpd_b  = total_debts + 50000 - (tpd_in + tpd_out) - super_dep - liquid

    # Strategy C — Self-Insurance Alternative (Life/TPD only): debts + $50k buffer,
    # ignoring super and other assets entirely (existing cover still deducted).
    # Triggered when Strategy A is at or below Strategy B -- the asset-rich,
    # low-debt cohort where B's buffer has been eroded to bare debts.
    life_c = max(total_debts, total_debts + 50000 - life_ret)
    tpd_c  = max(total_debts, total_debts + 50000 - (tpd_in + tpd_out))
    life_self_insurance = life_in_scope and life_a <= life_b
    tpd_self_insurance  = tpd_in_scope and tpd_a <= tpd_b

    strategy_a, strategy_b = build_strategy_ab(
        life_a, tpd_a, trauma_a, recommended_benefit, waiting, ip_period,
        life_b, tpd_b, total_debts,
        life_in_scope=life_in_scope, tpd_in_scope=tpd_in_scope, ip_in_scope=ip_in_scope,
    )

    return {
        "calculation_method": "appendix_a_direct",
        "life": {
            "strategy_a_dime": {
                "d_debts": round(other_debts),
                "i_income": round(i_income),
                "m_mortgage": mortgage,
                "e_expenses": round(e_expenses),
                "child_raising_total": child_raising_total,
                "funeral_expenses": funeral,
                "subtotal": round(dime_subtotal),
                "less_existing": round(less_life),
                "cover_required": life_a,
            },
            "strategy_c_self_insurance": {
                "cover_required": round(life_c),
                "triggered": life_self_insurance,
                "basis": ("Total debts + $50,000 buffer, ignoring super and other assets "
                          "entirely (existing cover still deducted)."),
            },
        },
        "tpd": {
            "ip_benefit_period": ip_period,
            "strategy_a_needs": {"cover_required": tpd_a},
            "strategy_c_self_insurance": {
                "cover_required": round(tpd_c),
                "triggered": tpd_self_insurance,
                "basis": ("Total debts + $50,000 buffer, ignoring super and other assets "
                          "entirely (existing cover still deducted)."),
            },
        },
        "ip": {
            "annual_gross_income": gross,
            "monthly_gross_benefit_70pct": round(benefit_70),
            "recommended_monthly_benefit_gross": round(recommended_benefit),
            "marginal_tax_rate": marginal,
            "after_tax_monthly_benefit": round(after_tax_benefit),
            "suggested_waiting_period": waiting,
            "recommended_benefit_period": ip_period,
        },
        "trauma": {
            "strategy_a_recovery": {
                "medical_costs": 65000,
                "income_gap_ip_wait": 0,
                "living_expenses_recovery": round(living_expenses_recovery),
                "modifications_debt_buffer": 140000,
                "subtotal": round(65000 + 15000 + living_expenses_recovery + 40000 + 100000),
                "less_savings_existing": round(liquid + trauma_exist),
                "cover_required": trauma_a,
            },
        },
        "strategy_a": strategy_a,
        "strategy_b": strategy_b,
    }


def extract_from_file(xlsx_path, inputs, allow_appendix_a=False):
    """Extract results from a recalculated v3.1+ file (single-method Strategy A/B).

    Cell map matches 'Insurance Needs Calculator v3.6' — verified cell-by-cell
    against the live v3.6 cover sheets (the row map was carried over from the
    2026-09-17 Fact-Finder restructure and confirmed unchanged for v3.6). Each
    cover sheet places Strategy A in column B (0-indexed col 1), Strategy B in
    column C (col 2) and Strategy C in column D (col 3, Life/TPD only), one figure
    each. Rows are 0-indexed. If the template layout changes, update this map and
    re-verify against a known client.
    """
    sheets = load_sheets(xlsx_path)
    A = 1  # Strategy A column (B), 0-indexed
    B = 2  # Strategy B column (C), 0-indexed
    Cc = 3  # Strategy C column (D), 0-indexed -- Life/TPD only (self-insurance alternative)

    def s(rows, r, c):
        return safe_num(cell(rows, r, c))

    _, life_rows  = find_sheet(sheets, "Life Insurance")
    _, tpd_rows   = find_sheet(sheets, "TPD Insurance")
    _, ip_rows    = find_sheet(sheets, "Income Protection")
    _, trma_rows  = find_sheet(sheets, "Trauma Insurance")
    _, ff_rows    = find_sheet(sheets, "Fact Finder")

    def is_out_of_scope(raw):
        return isinstance(raw, str) and "out of scope" in raw.lower()

    # Cover-scope toggles and income-replacement-period overrides (rows 60-67,
    # 0-idx 60-66) — adviser-set from KYC, read back here for the audit trail
    # regardless of which path (calamine/openpyxl) produced them.
    def ff_cell(r, c=1):
        return cell(ff_rows, r, c) if ff_rows else None

    life_years_override = ff_cell(63)   # B64 (1-idx) -> 0-idx row 63
    tpd_years_override   = ff_cell(64)  # B65
    life_target_note     = ff_cell(65)  # B66 -- client-documented reference figure
    tpd_target_note      = ff_cell(66)  # B67

    # Did LibreOffice actually recalculate on load? The Life Strategy-A income
    # replacement (B4 = years-to-retire × gross) is > 0 for any working primary
    # client, and IP gross monthly income (B5) is > 0 for anyone getting IP advice.
    # If BOTH are blank/zero the file was NOT recalculated. Do NOT sentinel on a
    # cover_required cell — those can legitimately be $0 (e.g. assets > need).
    _SENTINEL_CELL = "Life Insurance!B4 / Income Protection!B5"
    recalc_ok = (bool(life_rows) and s(life_rows, 3, A) > 0) or (bool(ip_rows) and s(ip_rows, 4, A) > 0)
    if not recalc_ok:
        # LibreOffice did NOT recalculate the workbook, so the real (Excel-formula) cover
        # figures are unavailable. The Appendix A direct reimplementation is a DIFFERENT
        # calculation — it omits the Medicare levy, so its cover figures differ from the
        # firm's calculator by ~2% of income. Do NOT silently substitute it into an advice
        # deliverable: hard stop and make the operator either fix the recalculation or
        # explicitly approve the Appendix A method.
        if not allow_appendix_a:
            print(f"ERROR: the Insurance Needs Calculator was not recalculated — sentinel "
                  f"cells {_SENTINEL_CELL} (Strategy A income replacement / IP gross income) "
                  f"are not > 0 as they would be for any real working client. No cached "
                  f"formula values found (LibreOffice recalc-on-load likely failed).",
                  file=sys.stderr)
            print("STOP: refusing to fall back to the Appendix A direct calculation "
                  "automatically. Appendix A OMITS the Medicare levy and yields different "
                  "cover figures (~2% of income) than the firm's calculator, which would "
                  "silently change the advice.", file=sys.stderr)
            print("Fix: ensure LibreOffice is installed and the recalc step (SOA/inscalc "
                  "Step 3) succeeded, then re-run. OR, if Appendix A is genuinely acceptable "
                  "for this client, re-run with --allow-appendix-a to approve it explicitly.",
                  file=sys.stderr)
            sys.exit(2)
        print("⚠ No cached formula values found (file not recalculated) — using Appendix A "
              "direct calculation (Medicare levy omitted) BY EXPLICIT APPROVAL "
              "(--allow-appendix-a).", file=sys.stderr)
        return direct_calculate(inputs)

    # ── Life — Strategy A (DIME), col B; Strategy B, col C ──────────────────────
    # Rows (0-idx, current layout post the 2026-09-17 Fact-Finder restructure):
    # 2=D debts (excl. mortgage), 3=I income repl, 4=M mortgage, 5=E education,
    # 6=Funeral/End-of-Life ($25k, NEW — both A & B), 7=+$50k buffer (blank for A),
    # 8=less Cash/Offset incl. Super (now applies to BOTH A & B, was A-only pre-restructure),
    # 9=less existing Life cover, 12=sum insured. Mortgage moved out of Fact Finder's
    # Total Debts (B30) into the Expenses section (B17) — the M row and Strategy B's
    # debt row both now pull FactFinder!B17 directly instead of relying on B30.
    life_raw_a      = cell(life_rows, 12, A)
    life_raw_b      = cell(life_rows, 12, B)
    life_in_scope   = not is_out_of_scope(life_raw_a)
    life_a_gross    = (s(life_rows, 2, A) + s(life_rows, 3, A) + s(life_rows, 4, A)
                        + s(life_rows, 5, A) + s(life_rows, 6, A))
    life_a_less     = abs(s(life_rows, 8, A)) + abs(s(life_rows, 9, A))
    life_a_cover    = 0.0 if not life_in_scope else safe_num(life_raw_a)
    life_b_cover    = 0.0 if not life_in_scope else safe_num(life_raw_b)
    life_raw_c      = cell(life_rows, 12, Cc)
    life_c_cover    = 0.0 if not life_in_scope else safe_num(life_raw_c)
    # Row 15 (1-idx, 0-idx row 14): "Self-insurance scenario?" trigger text --
    # YES when Strategy A is at or below Strategy B (the asset-rich, low-debt
    # cohort where B's $50k buffer has been eroded to bare debts by the asset
    # offset). Recomputed here too (not just read) so it's correct even off
    # the Appendix A fallback, which doesn't have this sheet cell at all.
    life_self_insurance = life_in_scope and not is_out_of_scope(life_raw_b) and life_a_cover <= life_b_cover
    life = {
        "strategy_a_dime": {
            "d_debts":             s(life_rows, 2, A),
            "i_income":            s(life_rows, 3, A),
            "m_mortgage":          s(life_rows, 4, A),
            "e_expenses":          s(life_rows, 5, A),
            "child_raising_total": s(life_rows, 5, A),
            "funeral_expenses":    s(life_rows, 6, A),
            "subtotal":            round(life_a_gross),
            "less_existing":       round(life_a_less),
            "cover_required":      life_a_cover,
            "in_scope":            life_in_scope,
            "income_replacement_years_override": life_years_override,
            "documented_target_note": life_target_note,
        },
        "strategy_c_self_insurance": {
            "cover_required":  life_c_cover,
            "triggered":       life_self_insurance,
            "basis": ("Total debts + $50,000 buffer, ignoring super and other assets "
                      "entirely (existing cover still deducted)."),
        },
    }

    # ── TPD — Strategy A, col B; Strategy B, col C ──────────────────────────────
    # Rows: 2=total debts (now Fact Finder Total Debts + Mortgage combined, since
    # mortgage moved out of Fact Finder!B30 into the Expenses section, B17 --
    # unlike Life, TPD keeps debts as one combined row rather than splitting D/M),
    # 3=income repl, 4=care/rehab, 5=home mods, 6=+$50k buffer, 7=less Cash/Offset
    # excl. Super (now applies to BOTH A & B), 8=less existing, 11=sum insured.
    tpd_raw_a    = cell(tpd_rows, 11, A)
    tpd_raw_b    = cell(tpd_rows, 11, B)
    tpd_in_scope = not is_out_of_scope(tpd_raw_a)
    tpd_a_cover  = 0.0 if not tpd_in_scope else safe_num(tpd_raw_a)
    tpd_b_cover  = 0.0 if not tpd_in_scope else safe_num(tpd_raw_b)
    tpd_raw_c    = cell(tpd_rows, 11, Cc)
    tpd_c_cover  = 0.0 if not tpd_in_scope else safe_num(tpd_raw_c)
    tpd_self_insurance = tpd_in_scope and not is_out_of_scope(tpd_raw_b) and tpd_a_cover <= tpd_b_cover
    tpd = {
        "ip_benefit_period": str(cell(ip_rows, 14, A) or inputs.get("ip_benefit_period", "To age 65")),
        "strategy_a_needs": {
            "total_debts":             s(tpd_rows, 2, A),
            "income_replacement":      s(tpd_rows, 3, A),
            "care_rehab":              s(tpd_rows, 4, A),
            "home_modifications":      s(tpd_rows, 5, A),
            "less_existing":           round(abs(s(tpd_rows, 7, A)) + abs(s(tpd_rows, 8, A))),
            "cover_required":          tpd_a_cover,
            "in_scope":                tpd_in_scope,
            "income_replacement_years_override": tpd_years_override,
            "documented_target_note": tpd_target_note,
        },
        "strategy_c_self_insurance": {
            "cover_required":  tpd_c_cover,
            "triggered":       tpd_self_insurance,
            "basis": ("Total debts + $50,000 buffer, ignoring super and other assets "
                      "entirely (existing cover still deducted)."),
        },
    }

    # ── Income Protection — col B (A), col C (B) ────────────────────────────────
    # Rows: 4=gross monthly income, 5=benefit 70%, 6=less existing IP,
    # 7=net additional benefit, 10=sick leave available (working days),
    # 11=effective waiting period (text), 14=benefit period (text),
    # 17=monthly benefit. v3.1 has no marginal/after-tax cells — recompute them
    # from gross income (ATO 2025-26).
    #
    # The waiting period is derived from row 10 (raw sick-leave WORKING days), not
    # row 11: populate_inscalc.py now writes the already-snapped "60 days" into
    # row 11, and converting that again (×7/5) would push it to 90 days. Row 11 is
    # only the fallback for a calculator without the row-10 figure.
    sick_days_raw = cell(ip_rows, 10, A)
    if isinstance(sick_days_raw, (int, float)):
        ip_wait_a  = snap_waiting_period(sick_days_raw, business_days=True)
        ip_wait_basis = describe_sick_leave_wait(sick_days_raw)
    else:
        ip_wait_a  = snap_waiting_period(cell(ip_rows, 11, A), business_days=True)
        ip_wait_basis = ""
    ip_raw_a        = cell(ip_rows, 17, A)
    ip_in_scope     = not is_out_of_scope(ip_raw_a)
    ip_annual_gross = s(ip_rows, 4, A) * 12
    if ip_annual_gross <= 0:
        ip_annual_gross = inputs.get("annual_gross_income", 0)
    ip_benefit_70   = s(ip_rows, 5, A)
    ip_recommended  = 0.0 if not ip_in_scope else safe_num(ip_raw_a)
    ip_marginal     = marginal_rate(ip_annual_gross)
    ip = {
        "annual_gross_income":               round(ip_annual_gross),
        "monthly_gross_benefit_70pct":       round(ip_benefit_70),
        "recommended_monthly_benefit_gross": round(ip_recommended),
        "marginal_tax_rate":                 ip_marginal,
        "after_tax_monthly_benefit":         round(ip_benefit_70 * (1 - ip_marginal)),
        "suggested_waiting_period":          ip_wait_a,
        "waiting_period_basis":              ip_wait_basis,
        "recommended_benefit_period":        str(cell(ip_rows, 14, A) or inputs.get("ip_benefit_period", "To age 65")),
        "in_scope":                          ip_in_scope,
    }

    # ── Trauma — Strategy A (recovery cost), col B; Strategy B deferred ─────────
    # Rows: 4=medical, 5=rehab/mods, 6=income during recovery, 7=childcare,
    # 8=less existing, 11=sum insured (TEXT: "DEFERRED" or "$X").
    trauma_raw = cell(trma_rows, 11, A)
    trauma_deferred = isinstance(trauma_raw, str) and "defer" in trauma_raw.lower()
    trauma_a_cover = 0 if trauma_deferred else safe_num(trauma_raw)
    trauma = {
        "strategy_a_recovery": {
            "medical_costs":             s(trma_rows, 4, A),
            "rehab_modifications":       s(trma_rows, 5, A),
            "income_during_recovery":    s(trma_rows, 6, A),
            "childcare_domestic":        s(trma_rows, 7, A),
            "less_savings_existing":     round(abs(s(trma_rows, 8, A))),
            "cover_required":            trauma_a_cover,
            "deferred":                  trauma_deferred,
        },
    }

    # Total debts (incl. mortgage) — read from TPD row 2, which combines Fact Finder
    # Total Debts + Mortgage in one cell (Life splits the same two figures across its D
    # and M rows instead). Reported as strategy_b.total_debts and used for the gap/status,
    # not as a floor (Strategy B is not floored — see build_strategy_ab).
    total_debts = s(tpd_rows, 2, A)
    strategy_a, strategy_b = build_strategy_ab(
        life_a_cover, tpd_a_cover, trauma_a_cover,
        ip_recommended, ip["suggested_waiting_period"], ip["recommended_benefit_period"],
        life_b_cover, tpd_b_cover, total_debts,
        trauma_deferred=True,
        life_in_scope=life_in_scope, tpd_in_scope=tpd_in_scope, ip_in_scope=ip_in_scope,
    )

    return {
        "calculation_method": "calamine_cached_values" if USE_CALAMINE else "openpyxl_data_only",
        "life":   life,
        "tpd":    tpd,
        "ip":     ip,
        "trauma": trauma,
        "strategy_a": strategy_a,
        "strategy_b": strategy_b,
    }


def main():
    # --allow-appendix-a explicitly approves the Medicare-levy-omitting direct fallback
    # when LibreOffice recalculation is unavailable (otherwise extract_from_file hard-stops).
    allow_appendix_a = "--allow-appendix-a" in sys.argv
    argv = [a for a in sys.argv if a != "--allow-appendix-a"]
    if len(argv) < 3:
        sys.exit("Usage: extract_results.py <calculator.xlsx> <output.json> "
                 "[inputs.json] [--allow-appendix-a]")

    calc_path = argv[1]
    out_path  = argv[2]
    explicit_inputs = argv[3] if len(argv) > 3 else None

    # Locate the ff_inputs.json written by extract_ff_inputs.py. That script names
    # it "<client_slug>_ff_inputs.json", but the calculator file is named
    # "Insurance Needs Calculator - <Client Name>.xlsx" — so a naive
    # basename-swap never matches. Try, in order: an explicit path arg; a companion
    # file next to the calculator; the calculator basename in the temp dir; the
    # client-name slug derived from the calculator name; and finally, if exactly one
    # "*_ff_inputs.json" exists in the temp dir OR next to the calculator, use it.
    #
    # 2026-09-23 (Matthew Kerrigan): temp_dir here is the standard /tmp/inscalc_temp
    # scratch location used mid-pipeline, but a calculator run a second time straight
    # from its final landed location (a client's Brightly/ folder, not the scratch
    # dir) never matched any candidate, silently computing from empty inputs --
    # not the Appendix A hard-stop (the calculator was still genuinely recalculated),
    # but validate_inscalc.py's input-dependent checks (V2/V3/V5/...) silently never
    # fire without a real inputs block, which produced a false-positive
    # V3_CHILD_COST_NO_CHILD ("no dependent child on file") for a client with three.
    # calc_dir (the calculator's own directory) is now searched the same way.
    temp_dir = "/tmp/inscalc_temp"
    calc_dir = os.path.dirname(os.path.abspath(calc_path))
    calc_base = os.path.basename(calc_path)
    client_from_calc = re.sub(r"(?i)^insurance needs calculator\s*-\s*", "", calc_base).rsplit(".xlsx", 1)[0].strip()
    slug = re.sub(r"\s+", "_", client_from_calc)

    candidates = []
    if explicit_inputs:
        candidates.append(explicit_inputs)
    candidates += [
        calc_path.replace(".xlsx", "_ff_inputs.json"),
        os.path.join(temp_dir, calc_base.replace(".xlsx", "_ff_inputs.json")),
        os.path.join(temp_dir, f"{slug}_ff_inputs.json"),
        os.path.join(calc_dir, calc_base.replace(".xlsx", "_ff_inputs.json")),
        os.path.join(calc_dir, f"{slug}_ff_inputs.json"),
    ]
    inputs_candidate = next((c for c in candidates if c and os.path.exists(c)), None)
    if inputs_candidate is None:
        loose = glob.glob(os.path.join(temp_dir, "*_ff_inputs.json"))
        loose += glob.glob(os.path.join(calc_dir, "*_ff_inputs.json"))
        if len(loose) == 1:
            inputs_candidate = loose[0]

    inputs = {}
    if inputs_candidate and os.path.exists(inputs_candidate):
        with open(inputs_candidate, "r", encoding="utf-8") as f:
            d = json.load(f)
            inputs = d.get("inputs", {})
        print(f"  (inputs loaded from {inputs_candidate})", file=sys.stderr)
    else:
        print("  ⚠ No ff_inputs.json found — the Appendix A fallback would compute "
              "from empty inputs. Pass the inputs JSON as a 3rd argument if needed.",
              file=sys.stderr)

    results = extract_from_file(calc_path, inputs, allow_appendix_a=allow_appendix_a)

    # Wrap in full output envelope
    output = {
        "meta": {
            "calculator_path": calc_path,
            "extracted_at": datetime.datetime.now().isoformat(timespec="seconds"),
        },
        "inputs": inputs,
        **results,
    }

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(output, f, indent=2, ensure_ascii=False)

    print(f"✓ Results saved to {out_path}")

    # Print summary
    def fmt(v):
        return f"${v:,.0f}" if isinstance(v, (int, float)) else str(v)

    sa    = output.get("strategy_a", {})
    sb    = output.get("strategy_b", {})
    ip    = output.get("ip", {})
    sb_life = sb.get("life", {}) or {}
    sb_tpd  = sb.get("tpd", {}) or {}

    print("\n── Insurance Needs Analysis ──────────────────────────")
    print(f"                      Strategy A        Strategy B")
    print(f"Life:                 {fmt(sa.get('life_recommended',0)):<17} {fmt(sb_life.get('sum_insured',0))}")
    print(f"TPD:                  {fmt(sa.get('tpd_recommended',0)):<17} {fmt(sb_tpd.get('sum_insured',0))}")
    print(f"IP (monthly gross):   {fmt(sa.get('ip_monthly_gross',0)):<17} {fmt(sa.get('ip_monthly_gross',0))}")
    print(f"IP  after-tax:        {fmt(ip.get('after_tax_monthly_benefit',0))}/month")
    print(f"IP  waiting / period: {sa.get('ip_waiting_period','')} / {sa.get('ip_benefit_period','')}   vs  90 days / 2 years")
    print(f"Trauma:               {fmt(sa.get('trauma_recommended',0)):<17} DEFERRED")
    print("─────────────────────────────────────────────────────")


if __name__ == "__main__":
    import re
    main()
