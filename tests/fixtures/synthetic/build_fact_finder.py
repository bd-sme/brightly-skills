#!/usr/bin/env python3
"""
Builds the synthetic Fact Finder .xlsx from tests/fixtures/synthetic/case.py.

Writes three sheets against the row layout confirmed from the real extraction code:
  - "Fact Finder"    — the primary numeric row/col=2 (column B) sheet read directly
                        by soatool/newsoatool's read_fact_finder (row refs verified
                        against newsoatool/soatool.py's _TH_MAP comments).
  - "Type Here"       — Field/Value label pairs, read by kycnote's extract_fact_finder.py
                        via label-text lookup (not row position) — populated with the
                        exact label strings kycnote's gf()/ff_gf() search for.
  - "Insurance Inputs" — the dedicated sheet inscalc/scripts/extract_ff_inputs.py reads
                        (rows 1-29, column B), per inscalc/SKILL.md's row table.

Deliberately leaves gaps where the case defines them (see case.DELIBERATE_GAPS) —
this is not a bug in the generator, it's the fixture doing its job.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from case import CASE

from openpyxl import Workbook


def build(out_path):
    wb = Workbook()

    # ---------- "Fact Finder" sheet — numeric row/col=2 ----------
    ff = wb.active
    ff.title = "Fact Finder"

    def setB(row, value):
        ff.cell(row=row, column=2, value=value)

    c = CASE["client"]
    setB(8, c["super_access_age"])
    setB(9, c["retirement_age"])
    setB(10, c["title"])
    setB(11, c["first_name"])
    setB(12, c["middle_names"])
    setB(13, c["last_name"])
    setB(15, c["dob"])
    setB(16, c["phone"])
    setB(17, c["email"])
    setB(18, c["address"])
    setB(19, c["suburb"])
    setB(20, c["state"])
    setB(21, c["postcode"])
    setB(23, c["employment_status"])
    setB(28, c["occupation"])
    setB(29, c["job_title"])
    # Deliberately composite free-text — exercises income_from_freetext summing.
    setB(32, c["gross_income_freetext"])
    setB(34, c["sgc_percent"])
    setB(35, 0)  # salary sacrifice — scoped out
    setB(36, 0)
    setB(37, 0)
    setB(42, 800)  # spare income p/month — cell B42, per inscalc/SKILL.md's explicit
                    # "read spare income directly from Fact Finder sheet B42" rule

    m = CASE["marital_status"]
    setB(45, m)
    sp = CASE["spouse"]
    setB(46, sp["name"])
    setB(47, sp["dob"])
    setB(49, sp["income"])
    setB(50, sp["super_balance"])

    a = CASE["assets"]
    # Liquid savings cell is deliberately the non-numeric real-world quirk value.
    setB(71, a["liquid_savings_ff_cell"])
    setB(73, a["primary_residence_value"])
    setB(74, a["primary_residence_debt"])
    setB(75, a["investment_property_count"])
    setB(76, a["investment_property_value"])
    setB(77, a["investment_property_debt"])

    f1 = CASE["super_fund_1"]
    setB(91, f1["fund_type"])
    setB(92, f1["name"])
    setB(93, f1["investment_option"])
    setB(94, f1["balance"])
    setB(97, f1["five_yr_return_pct"])
    setB(99, f1["receiving_contributions"])
    ins = f1["insurance"]
    setB(100, ins["insured_by_fund"])
    setB(101, "")  # approx insurance commencement — not material to this case
    setB(102, ins["life_sum_insured"])
    setB(103, ins["tpd_sum_insured"])
    setB(104, ins["ip_monthly_benefit"])
    setB(105, "")
    setB(106, "")
    setB(107, ins["annual_premium"])
    setB(108, ins["underwriting"])
    setB(109, ins["external_rollover_funded"])
    setB(112, "Non-binding")

    # Second fund-name-slot column (column D = 4) holds "TAL" — an EXTERNAL
    # INSURER's name, not a super fund — with that policy's Life/TPD figures
    # against it, on the SAME "Fact Finder" sheet/rows soatool.py's FUND_COLS
    # reads (columns B, D, F, H, J, L). This is the exact real-world shape that
    # produced "Mercer Super Trust, TAL Insurance" as a single current-fund
    # string (the Lange incident) — the entity model must reclassify it as a
    # standalone policy (case.DELIBERATE_GAPS["insurer_listed_as_extra_fund_row"]).
    ext = CASE["external_insurance"]
    _ext_life = sum(p["life_sum_insured"] for p in ext["policies"])
    _ext_tpd = sum(p["tpd_sum_insured"] for p in ext["policies"])
    _ext_premium = sum(p["annual_premium"] for p in ext["policies"])

    def setD(row, value):
        ff.cell(row=row, column=4, value=value)

    setD(91, "")
    setD(92, ext["insurer"])
    setD(94, 0)
    setD(100, "No")
    setD(102, _ext_life)
    setD(103, _ext_tpd)
    setD(104, 0)
    setD(107, _ext_premium)
    # Beneficiary/nominee name — numeric-sheet row 62. newsoatool's read_fact_finder()
    # reads THIS row (cell(62, 2)) for {{Beneficiary}}/relationship inference, not the
    # Type Here wide row below (that's kycnote's own reader) — omitting it left the
    # relationship placeholder ("[wife / husband / partner / child]") unresolvable.
    setB(62, sp["name"])

    # ---------- "Type Here" sheet — Field/Value label pairs (kycnote) ----------
    # kycnote's gf() reads row[1] (column B) as the label and row[2] (column C) as
    # the value — column A is left blank in the real template. Match that exactly.
    th = wb.create_sheet("Type Here")
    th.append(["", "Field", "Information"])
    rows = [
        ("Title", c["title"]),
        ("First Name", c["first_name"]),
        ("Middle Names", c["middle_names"]),
        ("Last Name", c["last_name"]),
        ("Date of Birth", c["dob"]),
        ("Home Address", c["address"]),
        ("Suburb", c["suburb"]),
        ("State", c["state"]),
        ("P/code", c["postcode"]),
        ("Preferred Contact method", "Phone"),
        ("Job Title", c["job_title"]),
        ("Occupation", c["occupation"]),
        ("Employer", c["employer"]),
        ("Employment Status", c["employment_status"]),
        ("How long have you been doing this job (years)?", c["years_in_job"]),
        ("Gross Income p.a $ [note: don't include investment income]", c["gross_income_freetext"]),
        ("SGC Percentage % (12% default)", c["sgc_percent"]),
        ("Salary sacrifice p.a. $", 0),
        ("Work with hazardous materials or heights above 3m?", "No"),
        ("Age they want to access their super?", c["super_access_age"]),
        ("Do you have money left over at the end of each pay cycle?", "Yes"),
        ("IF spare income - how much per month?", 800),
        ("Primary Residence", "Yes"),
        ("Value", a["primary_residence_value"]),
        ("Debt Remaining", a["primary_residence_debt"]),
        ("Do you have liquid assets such as cash and shares?", a["liquid_savings_ff_cell"]),
        ("If yes - what is the approximate amount?", ""),  # deliberately unresolved
        ("Have you been bankrupt in the last 7 years?", "No"),
        ("Marital Status", m),
        ("Spouse Name", sp["name"]),
        ("Occupation of spouse", sp["occupation"]),
        ("Income of spouse (P.A)", sp["income"]),
        ("Total balance of spouse's super", sp["super_balance"]),
        ("Do you have a will?", CASE["will"]),
        ("Alternatively - Approx. Height (cm)", CASE["health"]["height_cm"]),
        ("Alternatively - Approx. Weight (kg)", CASE["health"]["weight_kg"]),
        ("Have you smoked in the last 12 months?", CASE["health"]["smoker"]),
        ("Significant health issues or injuries? (i.e. Anything that has or could impact insurance)",
         CASE["health"]["significant_health_issues"]),
        ("Are you currently on a personal insurance claim?", CASE["health"]["active_insurance_claim"]),
        ("Additional Comments",
         "Two children — Zoe (11) and Hugo (8) — both financially dependent. Existing "
         "TAL policies flagged by adviser for over-insurance review."),
        ("KYC Adviser", CASE["meta"]["kyc_adviser"]),
        ("Fact Find Completed By", CASE["meta"]["fact_find_completed_by"]),
        ("Date Fact Find Completed", CASE["meta"]["fact_find_date"]),
    ]
    for label, value in rows:
        th.append(["", label, value])

    # ---------- "Type Here" wide rows — funds / dependants / beneficiaries ----------
    # extract_funds/extract_deps/extract_beneficiaries all read a WIDE layout: one
    # row per field label (column B), with up to 5 parallel values across columns
    # C-G (indices 2-6) — one column per fund/dependant/beneficiary slot, matched by
    # position, not a simple one-row-per-entity table. Match that exactly.
    def wide_row(label, *values):
        row = ["", label] + list(values)
        th.append(row)

    # Fund 1 (Mercer Super Trust) in column C (slot 1). Fund 2 slot (column D) holds
    # "TAL" — the EXTERNAL INSURER's name, not a super fund — with that policy's
    # Life/TPD figures against it. This is the exact real-world Fact Finder shape
    # that broke production (the Lange case): the entity model must reclassify a
    # fund-slot row whose name matches a known insurer as a standalone policy, never
    # a second super fund (case.DELIBERATE_GAPS["insurer_listed_as_extra_fund_row"]).
    ext = CASE["external_insurance"]
    _ext_life = sum(p["life_sum_insured"] for p in ext["policies"])
    _ext_tpd = sum(p["tpd_sum_insured"] for p in ext["policies"])
    _ext_premium = sum(p["annual_premium"] for p in ext["policies"])
    wide_row("Super Name", f1["name"], ext["insurer"])
    wide_row("Account Balance", f1["balance"], 0)
    wide_row("Investment Name", f1["investment_option"], "")
    wide_row("Life insurance", ins["life_sum_insured"], _ext_life)
    wide_row("TPD insurance", ins["tpd_sum_insured"], _ext_tpd)
    wide_row("Income protection (Per month)", ins["ip_monthly_benefit"], 0)
    wide_row("How much are the premiums (p.a)?", ins["annual_premium"], _ext_premium)
    wide_row("Default or Medically Underwritten?", ins["underwriting"], "Medically underwritten")
    wide_row("Is there insurance paid by this super fund?", ins["insured_by_fund"], "No")
    wide_row("Currently have a binding or non-binding death nomination?", "Non-binding", "")
    wide_row("5 Year Rolling Average net of fees", f1["five_yr_return_pct"], "")
    wide_row("Receiving contributions?", f1["receiving_contributions"], "No")
    wide_row("Fund Type (Accumulation/Defined Benefit)", f1["fund_type"], "")

    # Dependants — DELIBERATELY only Zoe (11) here, matching the Fact Finder's own
    # (incomplete) record. Hugo exists in reality (needs_calculator ages [11, 8]) but
    # is absent from this list — case.DELIBERATE_GAPS["dependant_count_mismatch"].
    dep = CASE["dependants_in_fact_finder"][0]
    wide_row("Why are they dependent on you?", "Full-time student, financially dependent")
    wide_row("What are the ages of your dependents?", dep["age"])
    # Same figure, ALSO on the numeric "Fact Finder" sheet (row 56, col B) — newsoatool's
    # read_fact_finder() reads dependant ages from there (cells_across(56)), not from the
    # "Type Here" wide row above (that's kycnote's own, separate reader). A real Fact
    # Finder uses one format or the other, never both; this fixture writes both sheets
    # fully so it exercises all three real parsers at once (see module docstring).
    setB(56, dep["age"])

    # Beneficiary — spouse, non-binding, 100% (matches FF row 112 = "Non-binding").
    wide_row("Name of who you want (if any) to get your super if you pass.", sp["name"])
    wide_row("Relationship", "Spouse")
    wide_row("Share", 1.0)

    # ---------- "Fact Finder" sheet — question/response rows for the 4 fields
    # kycnote reads via ff_gf() (row[0]=question, row[1]=response) — a DIFFERENT
    # layout to the numeric row/col=2 block above; both coexist in the same real
    # sheet since ff_gf() only matches rows where column A is non-empty, and the
    # numeric block above never writes column A. Placed in a scratch row range.
    ff.cell(row=300, column=1, value="What got you thinking about your Super")
    ff.cell(row=300, column=2, value="Wants to make sure the kids are looked after "
                                     "if anything happens to him, and to top up cover "
                                     "now that his income has grown.")
    ff.cell(row=301, column=1, value="What are you wanting to prioritise with your Super")
    ff.cell(row=301, column=2, value="Consolidating and reviewing existing insurance "
                                     "before adding anything new.")
    ff.cell(row=302, column=1, value="What age do you want to access your super")
    ff.cell(row=302, column=2, value=c["super_access_age"])
    ff.cell(row=303, column=1, value="If different to above, what age do you want to retire")
    ff.cell(row=303, column=2, value=c["retirement_age"])

    # ---------- "Risk Profile" sheet — present but minimal; the actual Q&A is
    # sourced from the call transcript, not this sheet, per kycnote/SKILL.md ----------
    rp = wb.create_sheet("Risk Profile")
    rp.append(["Field", "Information"])
    rp.append(["Assessed risk profile", CASE["risk_profile"]])

    # ---------- "Insurance Inputs" sheet — inscalc's dedicated primary source ----------
    ii = wb.create_sheet("Insurance Inputs")
    ii.append(["Field", "Value"])  # header, row 1 — data below starts row 2 (0-indexed row 1)
    nc = CASE["needs_calculator"]
    ii_rows = {
        1: nc["current_age"],
        2: nc["retirement_age"],
        3: "",  # deliberately blank — forces fallback to the FF sheet's composite text
        5: nc["partner_gross_income"],
        6: "",  # after-tax partner income — left to the calculator/fallback
        7: nc["years_income_to_leave_family"],
        8: nc["outstanding_mortgage"],
        # A REAL manual figure ($40,000) that does NOT include the $410,000
        # investment property debt on record in the Fact Finder itself — other_debts
        # must always be computed from the FF's own debt rows regardless (never
        # trust this cell as an "already includes everything" total); preflight must
        # REFUSE on the disagreement (case.DELIBERATE_GAPS
        # ["manual_other_debts_excludes_investment_loan"]).
        9: nc["manual_other_debts_cell"],
        10: nc["super_available_to_dependants"],
        # SME/paraplanner override — a deliberate manual entry on the calculator's own
        # Insurance Inputs sheet, distinct from BOTH the raw Fact Finder cell (row 71,
        # non-numeric "Yes") and the KYC-narrative-stated figure. extract_ff_inputs.py's
        # existing precedence (a numeric, non-yes/no ii(11) wins over the FF fallback)
        # means this SME figure is what the calculator actually uses — reproducing the
        # three-way liquid-savings conflict preflight must record and flag.
        11: nc["liquid_savings"],
        12: nc["child_ages"][0],
        13: nc["child_ages"][1] if len(nc["child_ages"]) > 1 else "",
        14: "", 15: "", 16: "",
        17: nc["existing_life_retained"],
        18: nc["existing_tpd_inside_super_retained"],
        19: nc["existing_tpd_outside_super_retained"],
        20: nc["existing_ip_retained"],
        21: nc["weeks_sick_leave_accrued"],
        22: nc["existing_trauma_retained"],
    }
    for row0, value in ii_rows.items():
        ii.cell(row=row0 + 1, column=2, value=value)  # +1: row 1 is the header

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    dest = sys.argv[1] if len(sys.argv) > 1 else "tests/fixtures/synthetic/whitfield/Fact_Finder_Whitfield.xlsx"
    p = build(dest)
    print(f"Fact Finder written: {p}")
