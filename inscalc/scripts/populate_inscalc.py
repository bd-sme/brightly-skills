#!/usr/bin/env python3
"""
populate_inscalc.py — inscalc Step 2
Copies the blank Insurance Needs Calculator v3.6 template and populates the
'Fact Finder' sheet with values from the ff_inputs JSON.

Usage:
    python3 populate_inscalc.py \
        --template <path_to_blank_template.xlsx> \
        --inputs   <path_to_ff_inputs.json> \
        --output   <output_path/Insurance Needs Calculator - Client Name.xlsx>
"""

import sys
import json
import argparse
import shutil
import os

try:
    import openpyxl
except ImportError:
    sys.exit("Missing dependency: pip3 install openpyxl")


# Mapping: input key -> (row, column) on the 'Fact Finder' sheet (1-indexed).
# v3.6 template layout -- see inscalc/SKILL.md "Insurance Inputs sheet -> calculator
# field mapping" for the Life/TPD/IP/Trauma sheet cells that read from these. The
# mapping was verified against the cross-sheet references consumed by the v3.6 cover
# tabs; re-verify with those references (not just labels) if the template changes.
FF_CELLS = {
    "current_age":               (4, 4),    # D4 -- value cell (C4 is the 'Client Age' label in v3.6); informational only
    "retirement_age":            None,      # unused under the v3.6 flat income-replacement model (no years-to-retirement)
    "annual_gross_income":       (10, 2),   # B10
    "partner_gross_income":      (11, 2),   # B11
    "outstanding_mortgage":      (17, 2),   # B17 -- v3.6 moved the mortgage BALANCE here (Life!B5 / TPD!B3 read it);
                                            # B25 is now 'Keep Empty'. NOTE: B17 also feeds the informational-only
                                            # Total Annual Expenses cell, a benign template quirk of Tom's v3.6 move.
    "other_debts":               (29, 2),   # B29
    "super_available_to_dependants": (34, 2),  # B34
    "liquid_savings":            (33, 2),   # B33
    "existing_life_cover":       (40, 2),   # B40
    "existing_ip_monthly":       (42, 2),   # B42
    "existing_trauma_cover":     (43, 2),   # B43
    "weeks_sick_leave":          None,      # derived -> sick leave days (B7), see below
}

# existing_tpd_inside_super + existing_tpd_outside_super are summed onto the single
# v3.1 "Existing TPD Cover" cell (B41) -- the template has no inside/outside split.
TPD_EXISTING_ROW = 41

CHILD_AGE_CELLS = [(50, 2), (51, 2), (52, 2)]  # B50, B51, B52 -- v3.1 has 3 slots, not 5

# ── Cover scope / override cells (added to fix the v3.1 undiscounted-DIME defect --
# see inscalc/SKILL.md "Respecting adviser/KYC overrides"). Written only when the
# agent captured a value from the KYC/conversation notes during Step 1; otherwise
# left blank so the calculator's own defaults (flat income replacement D6=5, in-scope)
# apply unchanged -- never silently override a client the agent found nothing documented for.
LIFE_IN_SCOPE_CELL   = (61, 2)   # B61
TPD_IN_SCOPE_CELL    = (62, 2)   # B62
IP_IN_SCOPE_CELL     = (63, 2)   # B63
LIFE_YEARS_OVERRIDE_CELL = (64, 2)  # B64
TPD_YEARS_OVERRIDE_CELL  = (65, 2)  # B65
LIFE_TARGET_NOTE_CELL    = (66, 2)  # B66
TPD_TARGET_NOTE_CELL     = (67, 2)  # B67

TRAUMA_IN_SCOPE_CELL = (47, 2)   # B47 (existing, pre-dates this fix)
IP_BENEFIT_PERIOD_CELL = (46, 2)  # B46 -- calculator expects 2, 5, or 65


def find_sheet(wb, fragment):
    for name in wb.sheetnames:
        if fragment.lower() in name.lower():
            return wb[name]
    return None


# Sick leave is in WORKING days (5 per week); insurer waiting periods are CALENDAR
# days. The v3.6 template's 'Income Protection'!B12 was MAX(sick days, 30), so 40
# sick days showed as a "40 days" wait — not a real policy option, and it ignored
# weekends (40 working days = 8 weeks = 56 calendar days). Replace it with the
# nearest standard option, matching extract_results.snap_waiting_period(): the
# thresholds are the midpoints between options, a tie going to the shorter wait.
_CAL = "'Fact Finder'!B7*7/5"
SICK_LEAVE_WAIT_FORMULA = (
    f'=IF({_CAL}<=45,"30 days",IF({_CAL}<=75,"60 days",IF({_CAL}<=135,"90 days",'
    f'IF({_CAL}<=272.5,"6 months",IF({_CAL}<=547.5,"1 year","2 years")))))'
)
SICK_LEAVE_WAIT_WORKING_FORMULA = (
    "='Fact Finder'!B7&\" sick days = \"&ROUND('Fact Finder'!B7/5,2)&\" weeks = \""
    f"&ROUND({_CAL},0)&\" calendar days → nearest standard waiting period\""
)


def _set_sick_leave_waiting_formula(wb):
    ip = find_sheet(wb, "Income Protection")
    if ip is None or ip["A12"].value != "Effective Waiting Period":
        print("WARNING: 'Income Protection'!A12 is not 'Effective Waiting Period' -- "
              "template layout changed; waiting-period formula left as-is.", file=sys.stderr)
        return
    ip["B12"] = SICK_LEAVE_WAIT_FORMULA
    ip["D12"] = SICK_LEAVE_WAIT_WORKING_FORMULA
    instr = find_sheet(wb, "Instructions")
    if instr is not None and isinstance(instr["A19"].value, str):
        instr["A19"] = instr["A19"].value.replace(
            "sick leave days or 30-day floor",
            "sick leave in weeks (days ÷ 5) → calendar days, nearest standard option, 30-day floor")


def _truthy_yes(val):
    return isinstance(val, str) and val.strip().lower() in ("no",)


def main():
    parser = argparse.ArgumentParser(description="Populate Insurance Needs Calculator v3.6")
    parser.add_argument("--template", required=True, help="Path to blank v3.6 template .xlsx")
    parser.add_argument("--inputs",   required=True, help="Path to ff_inputs JSON")
    parser.add_argument("--output",   required=True, help="Output .xlsx path")
    args = parser.parse_args()

    with open(args.inputs, "r", encoding="utf-8") as f:
        data = json.load(f)
    inputs = data.get("inputs", {})
    flags = data.get("flags", {})
    # Fields corrected via Brightly/overrides.json count as EXPLICIT even when the
    # raw Fact Finder cell was blank (which would otherwise read as "defaulted").
    overridden_fields = {o.get("field") for o in data.get("overrides_applied", [])}

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    shutil.copy2(args.template, args.output)
    print(f"Copied template to: {args.output}")

    wb = openpyxl.load_workbook(args.output, keep_vba=False)
    ff = find_sheet(wb, "Fact Finder")
    if ff is None:
        ff = wb.active
        print("WARNING: Could not find 'Fact Finder' sheet; using active sheet.", file=sys.stderr)

    written = []

    def write(row_col, value, label):
        if row_col is None or value is None or value == "":
            return
        if isinstance(value, str) and value.strip().lower() in ("nan", "none", ""):
            return
        r, c = row_col
        ff.cell(row=r, column=c, value=value)
        written.append((f"R{r}C{c}", label, value))

    # ── Standard fields ──────────────────────────────────────────────────────
    for key, cell_pos in FF_CELLS.items():
        write(cell_pos, inputs.get(key), key)

    # NOTE: v3.6 removed the years-to-retirement income-replacement basis entirely.
    # Income replacement is now a FLAT per-client figure defaulting to 5 years in
    # the template's D6 cell ("Income Replacement Set as 5 for all clients" --
    # Tom's v3.6 decision), overridable per cover via B64/B65 below. We therefore
    # no longer derive or write a years-to-retirement value to C6 (which is now the
    # "Income Replacement" label cell) -- doing so reintroduced the million-dollar
    # Life figures for younger clients that the restructure removed.

    # Number of dependent children (B6)
    children = inputs.get("children_ages", []) or []
    write((6, 2), len([a for a in children if isinstance(a, int) and a > 0]), "num_dependent_children")

    # Sick leave -- v3.1 expects DAYS; ff_inputs stores WEEKS (existing convention
    # shared with the old v2.0 pipeline). Convert weeks -> business days (x5).
    weeks = inputs.get("weeks_sick_leave")
    if isinstance(weeks, (int, float)):
        write((7, 2), round(weeks * 5), "sick_leave_days")
    _set_sick_leave_waiting_formula(wb)

    # Existing TPD cover -- sum inside + outside super onto the single v3.1 cell.
    tpd_in  = inputs.get("existing_tpd_inside_super", 0) or 0
    tpd_out = inputs.get("existing_tpd_outside_super", 0) or 0
    if tpd_in or tpd_out:
        write((TPD_EXISTING_ROW, 2), tpd_in + tpd_out, "existing_tpd_cover_combined")

    # Child ages -- only write positive integers, leave blank otherwise (a blank
    # slot means "no child", not age 0 -- writing 0 is a documented production
    # defect from the v2.0 pipeline, guarded against here too).
    for i, cell_pos in enumerate(CHILD_AGE_CELLS):
        if i < len(children):
            age = children[i]
            if isinstance(age, int) and age > 0:
                write(cell_pos, age, f"child_{i+1}_age")

    # ── IP benefit period (B46) -- calculator expects 2, 5, or 65 ───────────────
    ip_period = str(inputs.get("ip_benefit_period", "") or "")
    if ip_period and ip_period.upper() != "NOT CONFIRMED":
        if "65" in ip_period or "to age" in ip_period.lower():
            write(IP_BENEFIT_PERIOD_CELL, 65, "ip_benefit_period")
        else:
            digits = "".join(ch for ch in ip_period if ch.isdigit())
            if digits:
                write(IP_BENEFIT_PERIOD_CELL, int(digits), "ip_benefit_period")

    # ── Cover scope toggles -- default blank (= in scope) unless the agent
    # captured an explicit decline from the KYC/conversation notes during Step 1.
    # See inscalc/SKILL.md for the full mechanism and why this exists (the
    # Finley Fenwick / book-wide sweep finding: a client who declined a cover
    # entirely must never receive a computed dollar "recommendation" for it). ──
    for key, cell_pos, label in (
        ("life_in_scope",  LIFE_IN_SCOPE_CELL,  "life_in_scope"),
        ("tpd_in_scope",   TPD_IN_SCOPE_CELL,   "tpd_in_scope"),
        ("ip_in_scope",    IP_IN_SCOPE_CELL,    "ip_in_scope"),
        ("trauma_in_scope", TRAUMA_IN_SCOPE_CELL, "trauma_in_scope"),
    ):
        val = inputs.get(key)
        if val is False or _truthy_yes(val):
            write(cell_pos, "NO", label)
        elif val is True or (isinstance(val, str) and val.strip().lower() == "yes"):
            write(cell_pos, "YES", label)
        # else: leave blank -- calculator default is in-scope (YES)

    # ── Income-replacement period overrides (v3.6 flat-5 model) ───────────────
    # v3.6 defaults income replacement to a FLAT 5 years for every client (the
    # template's D6 cell). Life/TPD fall back to D6 whenever the override cells
    # B64/B65 are BLANK. So we write B64/B65 ONLY when the adviser/KYC EXPLICITLY
    # documented an income-replacement period -- never from the blank-Fact-Finder
    # default, because years_income_to_leave_family falls back to 1, which would
    # silently pull every client's flat 5 back down to 1. "Explicit" = the field
    # was not defaulted (or was corrected via overrides.json). A value of 0 is a
    # meaningful explicit figure (debt-clearance-only, e.g. Finley Fenwick) and is
    # written, not treated as missing.
    # Single, no dependants (extract_ff_inputs.py): Life gets 0 years of its own and
    # B65 stays blank so TPD keeps the flat 5. extract_results.py lifts Life to TPD.
    if flags.get("life_income_replacement_zeroed_single_no_dependants"):
        write(LIFE_YEARS_OVERRIDE_CELL, 0, "life_income_replacement_zeroed_single_no_dependants")

    years_life = inputs.get("years_income_to_leave_family")
    life_explicit = (
        not flags.get("years_income_to_leave_family_defaulted", False)
        or "years_income_to_leave_family" in overridden_fields
    )
    if isinstance(years_life, (int, float)) and life_explicit:
        write(LIFE_YEARS_OVERRIDE_CELL, int(years_life), "life_income_replacement_years_override")

    # TPD: write its own explicit figure when one exists; otherwise, if Life is an
    # explicit figure that TPD was defaulted from, carry it (preserving the
    # no-dependants protection -- a Life period deliberately set to 0 must reach
    # TPD too). With neither, leave B65 blank so TPD also uses the flat D6=5.
    years_tpd = inputs.get("tpd_income_replacement_years")
    tpd_explicit = not flags.get("tpd_income_replacement_years_defaulted_from_life", False)
    if isinstance(years_tpd, (int, float)) and tpd_explicit:
        write(TPD_YEARS_OVERRIDE_CELL, int(years_tpd), "tpd_income_replacement_years_override")
    elif isinstance(years_life, (int, float)) and life_explicit:
        write(TPD_YEARS_OVERRIDE_CELL, int(years_life), "tpd_income_replacement_years_from_explicit_life")

    # ── Client-documented target figures (reference only -- never used in the
    # formula; validate_inscalc.py's V11 check surfaces a mismatch for the
    # adviser to resolve, it is never silently substituted). ──────────────────
    write(LIFE_TARGET_NOTE_CELL, inputs.get("life_target_note"), "life_target_note")
    write(TPD_TARGET_NOTE_CELL, inputs.get("tpd_target_note"), "tpd_target_note")

    wb.save(args.output)
    print(f"✓ Calculator populated and saved: {args.output}")
    print(f"  Cells written: {len(written)}")
    for pos, key, val in written:
        print(f"    {pos} [{key}] = {val}")


if __name__ == "__main__":
    main()
