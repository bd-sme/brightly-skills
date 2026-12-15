#!/usr/bin/env python3
"""
Single source of truth for the "Whitfield" synthetic regression case.

Every fixture file (Fact Finder, KYC note, insurance needs calculator, insurance
summary, fee workbook) is generated FROM this dict by generate_synthetic_case.py —
so cross-document figures reconcile by construction, except for the specific,
deliberate discrepancies listed under DELIBERATE_GAPS, which are the actual
regression targets for later workstreams (preflight-extraction, entity-model,
compliance-check).

Entirely fictional. Checked against tests/denylist.py — see
tests/scripts/check_denylist.py, run automatically as a pre-commit hook.
"""

CASE = {
    "client": {
        "title": "Mr",
        "first_name": "Marcus",
        "middle_names": "",
        "last_name": "Whitfield",
        "dob": "14/03/1985",
        "phone": "0412 555 0142",
        "email": "marcus.whitfield.test@example.invalid",
        "address": "14 Marlpit Way",
        "suburb": "Success",
        "state": "WA",
        "postcode": "6164",
        "employer": "Ridgeline Resources Pty Ltd",
        "job_title": "Site Operations Manager",
        "occupation": "Manages an open-pit mining operations team; office and site-based, no manual labour",
        "employment_status": "Full-time",
        "years_in_job": 6,
        "manual_labour": "No",
        # Deliberately composite/free-text WITH k-suffix magnitudes — the exact shape
        # that broke production (the Lange case, 2026-09-02): a parser that sums raw
        # digit tokens without applying the "k" (thousands) multiplier reads this as
        # $185 + $65 = $250 instead of $250,000. Exercises parse_money()'s plain
        # component-sum path (no explicit "total" marker present).
        "gross_income_freetext": "$185k base + $65k annual bonus",
        "gross_income_total": 250000,
        "sgc_percent": 12,
        "super_access_age": 60,
        "retirement_age": 65,
    },
    "spouse": {
        "name": "Elena Whitfield",
        "dob": "02/11/1987",
        "occupation": "Marketing Director",
        "income": 175000,
        "super_balance": 210000,
    },
    "marital_status": "Married",
    "will": "Yes",
    "health": {
        "height_cm": 181,
        "weight_kg": 88,
        "smoker": "No",
        "significant_health_issues": "No",
        "active_insurance_claim": "No",
    },
    # Fact Finder's own dependant list shows ONE child — deliberately incomplete;
    # the needs calculator is run with TWO ages (see needs_calculator below).
    # This reproduces the "FF shows 1 dependant, inscalc ages don't match" gap.
    "dependants_in_fact_finder": [
        {"name": "Zoe Whitfield", "age": 11, "relationship": "Daughter"},
    ],
    # The true picture (from the call / conversation notes) — two children.
    "dependants_actual": [
        {"name": "Zoe Whitfield", "age": 11},
        {"name": "Hugo Whitfield", "age": 8},
    ],
    "assets": {
        "primary_residence_value": 780000,
        "primary_residence_debt": 310000,
        # Investment property + loan — Fact Finder rows 76 (value) / 77 (debt).
        # inscalc's extract_ff_inputs.py does NOT currently read these rows at all —
        # this is the "missing investment loan" gap preflight-extraction must close.
        "investment_property_count": 1,
        "investment_property_value": 520000,
        "investment_property_debt": 410000,
        # Liquid savings — deliberately ambiguous. The Fact Finder cell is the
        # non-numeric "Yes" (a documented, common real-world quirk). The KYC note
        # states one figure from the call; a separate SME/paraplanner override sets
        # a DIFFERENT figure on record. Three-way conflict, none of them silently
        # correct — the point of the fixture.
        "liquid_savings_ff_cell": "Yes",
        "liquid_savings_kyc_stated": 30000,
        "liquid_savings_sme_override": 65000,
    },
    "super_fund_1": {
        "name": "Mercer Super Trust",
        "investment_option": "MySuper Growth",
        "balance": 342650,
        "five_yr_return_pct": 7.8,
        "receiving_contributions": "Yes",
        "fund_type": "Accumulation",
        # Group cover held inside this fund — no IP, no Trauma anywhere in the case.
        "insurance": {
            "insured_by_fund": "Yes",
            "life_sum_insured": 250000,
            "tpd_sum_insured": 250000,
            "ip_monthly_benefit": 0,
            "annual_premium": 468.30,
            "underwriting": "Default (auto-accept, no medical)",
            "external_rollover_funded": "No",
        },
    },
    # Two STACKED policies from one standalone insurer — the dual-structure Tom-style
    # review case. Represented in the synthetic "insurance summary" document, not the
    # Fact Finder (matches how a real external-insurer quote is supplied).
    "external_insurance": {
        "insurer": "TAL",
        "policies": [
            {
                "policy_number": "TAL-PN-774213",
                "type": "Life + TPD (linked)",
                "life_sum_insured": 600000,
                "tpd_sum_insured": 600000,
                "annual_premium": 1284.50,
                "funding": "Personal (non-super)",
                "commenced": "18/06/2019",
            },
            {
                "policy_number": "TAL-PN-891026",
                "type": "Life + TPD (linked)",
                "life_sum_insured": 1200000,
                "tpd_sum_insured": 1200000,
                "annual_premium": 2610.75,
                "funding": "Rollover-funded from prior super consolidation",
                "commenced": "22/02/2023",
            },
        ],
        "ip_cover": None,
        "trauma_cover": None,
        "adviser_note": "Two stacked Life/TPD policies with the same insurer — total "
                         "Life/TPD exposure $1.8M against a $250,000 client-stated "
                         "target. Needs review for over-insurance before any new cover "
                         "is added.",
    },
    "scope": {
        "super": "in",
        "insurance": "in",
        "salary_sacrifice": "out",  # "not been included in this advice" per KYC
        "estate_planning": "in",
        "retirement": "in",
        "trauma": "out",
        "income_protection": "in",  # scoped in, but no existing cover anywhere
    },
    "risk_profile": "High Growth",
    "platform_recommendation": "Pearl X",
    "model_recommendation": "High Growth",
    # Needs-calculator specific: child ages ARE entered (both), but the workbook is
    # deliberately left un-recalculated (no LibreOffice pass) — reproduces the
    # "children_ages non-empty but child_raising_total is 0 / cached cells stale"
    # bug case the N1 integrity gate exists to catch.
    "needs_calculator": {
        "current_age": 41,
        "retirement_age": 65,
        "gross_income": 250000,
        "partner_gross_income": 175000,
        # The paraplanner typed "no" into the Insurance Inputs sheet's manual "Years
        # of income to leave your family" cell (a real-world shape — the same cell
        # that was "no" for the Lange case) — non-numeric, so extraction must fall
        # back to the inscalc SOP default of 1 year, not silently read as 0.
        "years_income_to_leave_family": "no",
        "outstanding_mortgage": 310000,
        # The paraplanner DID manually enter a figure here ($40,000) — but it's just
        # a placeholder personal-loan-sized figure that does NOT include the $410,000
        # investment property debt (FF row 77). other_debts must always be computed
        # from the Fact Finder's own debt rows regardless of what's in this manual
        # cell; preflight must REFUSE on the disagreement between the two (see
        # case.DELIBERATE_GAPS["manual_other_debts_excludes_investment_loan"]).
        "manual_other_debts_cell": 40000,
        "other_debts": 0,
        "super_available_to_dependants": 342650,
        "liquid_savings": 65000,  # matches the SME override, not the FF or KYC figure
        "child_ages": [11, 8],
        "existing_life_retained": 0,
        "existing_tpd_inside_super_retained": 0,
        "existing_tpd_outside_super_retained": 0,
        "existing_ip_retained": 0,
        "weeks_sick_leave_accrued": 4,
        "existing_trauma_retained": 0,
        "deliberately_stale_workbook": True,
    },
    "meta": {
        "adviser": "Thomas Strmecki",
        "kyc_adviser": "Thomas Strmecki",
        "fact_find_completed_by": "Marcus Whitfield",
        "fact_find_date": "12/08/2026",
        "meeting_date": "14/08/2026",
    },
}

# Documents the acceptance tests (later workstreams) check for. Kept alongside the
# case data so the regression test's expectations trace back to one place.
DELIBERATE_GAPS = {
    "missing_investment_loan": (
        "inscalc/scripts/extract_ff_inputs.py does not read FF rows 76/77 "
        "(investment property value/debt) at all — the $410,000 loan is invisible "
        "to the needs calculator and any downstream affordability check."
    ),
    "dependant_count_mismatch": (
        "Fact Finder dependants list has one child (Zoe, 11); needs_calculator "
        "child_ages has two ([11, 8]) — Hugo is not in the FF's own dependant list."
    ),
    "liquid_savings_conflict": (
        "Three different liquid-savings figures on record: FF cell is non-numeric "
        "'Yes', KYC narrative states $30,000, SME override sets $65,000 (used by "
        "needs_calculator). None should be silently preferred without a flag."
    ),
    "stale_workbook": (
        "needs_calculator.deliberately_stale_workbook=True — the generated "
        "calculator xlsx has child ages entered but was never recalculated, so "
        "cached formula cells (e.g. the Life Method-2 subtotal) read 0/blank "
        "despite children_ages being non-empty."
    ),
    "composite_income_text": (
        "client.gross_income_freetext is a composite string with 'k'-suffix "
        "magnitudes ('$185k base + $65k annual bonus'), not a bare number — "
        "exercises parse_money()'s component-sum path. This is the exact shape "
        "that broke production without a real k-multiplier (the Lange case)."
    ),
    "manual_other_debts_excludes_investment_loan": (
        "needs_calculator.manual_other_debts_cell ($40,000) is a real, paraplanner-"
        "entered Insurance Inputs figure that does NOT include the $410,000 "
        "investment property debt on record in the Fact Finder itself — "
        "other_debts must always be the Fact Finder's own sum ($410,000), and "
        "preflight must REFUSE (not just warn) on this disagreement."
    ),
    "years_income_non_numeric": (
        "needs_calculator.years_income_to_leave_family is the literal string "
        "'no' (a real-world Insurance Inputs manual-cell shape) — extraction must "
        "fall back to the inscalc SOP default of 1 year, not 0."
    ),
    "ip_benefit_period_unconfirmed": (
        "The Insurance Inputs sheet's manual IP-benefit-period cell (rows 26-29) "
        "is never populated in this fixture — extraction must render "
        "'NOT CONFIRMED', never silently default to 'To age 65'."
    ),
    "insurer_listed_as_extra_fund_row": (
        "The Fact Finder's second fund slot (column D) holds 'TAL' — an insurer "
        "name, not a super fund — with the external policy's Life/TPD figures "
        "against it. The entity model must reclassify this as a standalone policy, "
        "never a second super fund; 'Mercer Super Trust, TAL Insurance' must be "
        "impossible to produce as a single current-fund string."
    ),
    "cover_summary_pdf_only": (
        "TAL's existing-cover document is a PDF Certificate of Currency, not a "
        ".docx cover summary — read_existing_cover_summary() must support PDF "
        "(via pdftotext) so CurrentInsurer still resolves without one."
    ),
    "three_insurer_quote_no_marker": (
        "The synthetic insurance quote compares three insurers (TAL, Zurich, "
        "NEOS) side by side with no 'recommended' marker in the document — "
        "the recommended insurer must be a required adviser/overrides.json "
        "entry, never inferred from row order or price."
    ),
    "dual_policy_over_insurance": (
        "external_insurance has two STACKED Life/TPD policies from the same "
        "insurer (TAL) totalling $1.8M, against a client-stated target far lower — "
        "the exact over-insurance-needing-review shape, never a single clean figure."
    ),
    "fund_insurer_similarity_trap": (
        "super_fund_1.name ('Mercer Super Trust') and external_insurance.insurer "
        "('TAL') must never be concatenated into one display string or field — "
        "they are a different fund and a different insurer entirely (entity-model "
        "workstream)."
    ),
}
