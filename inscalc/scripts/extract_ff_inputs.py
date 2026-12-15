#!/usr/bin/env python3
"""
extract_ff_inputs.py — inscalc Step 1
Reads the Insurance Inputs sheet from a Brightday Fact Finder (.xlsx).
Falls back to the Fact Finder sheet for any missing/non-numeric values.
Outputs a JSON file to /tmp/inscalc_temp/<client>_ff_inputs.json

Usage:
    python3 extract_ff_inputs.py <path_to_ff.xlsx> [client_slug]
"""

import sys
import json
import os
import re
import datetime
import math

try:
    import pandas as pd
except ImportError:
    sys.exit("Missing dependency: pip3 install pandas openpyxl python-calamine")

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "shared"))
from parse_money import parse_money  # noqa: E402
from overrides import load_overrides, overrides_by_field  # noqa: E402

# Extracted-input fields an adviser override (Brightly/overrides.json) may
# replace, and where the corrected value is written back to the output.
_OVERRIDABLE_FIELDS = (
    "annual_gross_income", "other_debts", "years_income_to_leave_family",
    "liquid_savings", "ip_benefit_period",
    # 2026-09-14 (v3.1 cover-scope/override fix): captured from the KYC/conversation
    # notes during Step 1, not extracted from a Fact Finder cell — see inscalc/SKILL.md
    # "Respecting adviser/KYC overrides". Included here so a hand correction to one of
    # these (e.g. the adviser later confirms a cover should be back in scope) is
    # durable across re-runs via the same overrides.json mechanism as the rest.
    "life_in_scope", "tpd_in_scope", "ip_in_scope",
    "tpd_income_replacement_years", "life_target_note", "tpd_target_note",
    # 2026-09-16 (David Iacobucci, "retain existing cover" scenario): the FF's own
    # manual-entry retention note (Insurance Inputs row 27) only covers Life, and
    # requires hand-editing the live Fact Finder to invoke -- these give the same
    # paraplanner_instruction override mechanism a way to record a retained
    # existing Life/IP figure without touching the source file, for a client whose
    # recommendation is "keep what you have" rather than a fresh calculation.
    "existing_life_cover", "existing_ip_monthly",
)

TEMP_DIR = "/tmp/inscalc_temp"


def safe_num(val):
    """Convert a cell value to float, returning 0 on failure."""
    try:
        v = float(str(val).replace(",", "").replace("$", "").strip())
        if math.isnan(v):
            return 0.0
        return v
    except Exception:
        return 0.0


def is_numeric(val):
    """Return True if the value can be parsed as a non-NaN float."""
    try:
        v = float(str(val).replace(",", "").replace("$", "").strip())
        return not math.isnan(v)
    except Exception:
        return False


def parse_income(raw):
    """Return (value, is_freetext) for an income cell, via the shared parse_money()
    (2026-09-02 — this used to be its own ad-hoc regex that summed raw digit tokens
    with NO "k"/"m" magnitude multiplier: "$195k Base + 120k Bonus ($300k total)"
    parsed as $195 + $300 = $495, a real production incident. parse_money() applies
    the "explicit total wins" rule and correctly scales k/m suffixes."""
    if is_numeric(raw):
        return safe_num(raw), False
    if raw is None:
        return 0.0, False
    r = parse_money(raw)
    if r["value"] is not None:
        return r["value"], True
    return 0.0, False


def parse_date_to_age(val):
    """Parse a date value (Excel serial or string) and return age in years."""
    today = datetime.date.today()
    # Excel date serial
    try:
        n = float(val)
        if n > 1000:
            dob = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))
            age = today.year - dob.year - (1 if today < dob.replace(year=today.year) else 0)
            return age
    except Exception:
        pass
    # String date
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d %B %Y", "%d-%m-%Y", "%d/%m/%y"):
        try:
            dob = datetime.datetime.strptime(str(val).strip(), fmt).date()
            age = today.year - dob.year - (1 if today < dob.replace(year=today.year) else 0)
            return age
        except Exception:
            pass
    return None


def load_sheet(xlsx_path, sheet_name):
    """Load a sheet as a DataFrame (no header, all as object)."""
    try:
        df = pd.read_excel(xlsx_path, sheet_name=sheet_name, header=None, dtype=object)
        return df
    except Exception:
        return None


_SIMPLE_REF = re.compile(r"^=\s*(?:'([^']+)'|([A-Za-z0-9_ ]+))!\$?([A-Z]{1,3})\$?(\d+)\s*$")


def _formula_source_blank(xlsx_path, sheet, cell, max_hops=6):
    """Follow a chain of plain single-cell references (='Sheet'!B138) from
    sheet!cell to the cell holding a typed value. True when that cell is empty --
    i.e. the 0 Excel shows for the chain is a blank answer, not a typed 0.
    False on anything else (typed value, real formula, unreadable workbook)."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=False)
    except Exception:
        return False
    try:
        for _ in range(max_hops):
            if sheet not in wb.sheetnames:
                return False
            val = wb[sheet][cell].value
            if val is None or (isinstance(val, str) and not val.strip()):
                return True
            m = _SIMPLE_REF.match(val) if isinstance(val, str) else None
            if not m:
                return False
            sheet = m.group(1) or m.group(2).strip()
            cell = f"{m.group(3)}{m.group(4)}"
        return False
    finally:
        wb.close()


def ff_pattern_a(ff, row):
    """Pattern A — single value in column 1."""
    try:
        return ff.iloc[row, 1]
    except Exception:
        return None


def ff_pattern_b_sum(ff, row):
    """Pattern B — values in all odd columns, summed."""
    try:
        return sum(safe_num(ff.iloc[row, c]) for c in range(1, ff.shape[1], 2))
    except Exception:
        return 0.0


def parse_sick_leave(raw):
    """Parse a sick-leave cell into (number, unit) where unit is "hours",
    "days", "months", "weeks", or None if no unit label is present.

    The FF may store sick leave as "263 hours" or "20 hours" (a string with
    an explicit units suffix). 2026-09-23 (Trevor Simkin): this used to
    discard that suffix entirely and the caller guessed units from magnitude
    alone (raw > 52 => must be hours, since a year only has 52 weeks) —
    "92.5 hours" exceeded 52 so it converted correctly, but "20 hours" did
    not, so it was silently taken as 20 WEEKS (5 months) of sick leave
    instead of the true ~0.53 weeks. The units word itself is now checked
    first and always wins; the caller only falls back to the magnitude guess
    when this returns unit=None (a bare unlabelled number).

    2026-09-28 (Aniket Khairatkar): the same fix had no "days" case at all —
    "6 days" fell through to unit=None and the magnitude guess (6 <= 52) took
    it as 6 WEEKS instead of the true ~1.2 weeks (a standard 5-day work week).
    "day"/"days" is now recognised the same way "hour"/"week" already were.

    2026-09-29 (Trang Le): also had no "months" case — "3 months" fell through
    to the magnitude guess (3 <= 52) and was taken as 3 WEEKS instead of the
    true ~13 weeks (3 x 52/12). "month"/"months" is now recognised too.
    """
    s = str(raw).replace('$', '')
    m = re.match(r'[\s]*([\d,]+(?:\.\d+)?)', s)
    if not m:
        return 0.0, None
    num = float(m.group(1).replace(',', ''))
    if re.search(r'hour', s, re.IGNORECASE):
        return num, "hours"
    if re.search(r'day', s, re.IGNORECASE):
        return num, "days"
    if re.search(r'month', s, re.IGNORECASE):
        return num, "months"
    if re.search(r'week', s, re.IGNORECASE):
        return num, "weeks"
    return num, None


def _try_resolve_product_key(name):
    """Soft-import find_product_key from calc_fees (client-fee-comparison skill).

    Returns the verified platform_fees.json product key for a free-text fund name
    (e.g. 'REST' -> 'rest_super_accum', 'AustralianSuper' -> 'australiansuper_accum'),
    or None if the import fails or no confident unambiguous match is found.
    Never guesses — a None result means the fund needs manual identification.
    """
    try:
        import os as _os
        here = _os.path.dirname(_os.path.abspath(__file__))
        for rel in (
            _os.path.join(here, "..", "..", "client-fee-comparison", "scripts"),
            _os.path.join(here, "..", "..", "..", "client-fee-comparison", "scripts"),
        ):
            cand = _os.path.abspath(rel)
            if _os.path.isdir(cand):
                if cand not in sys.path:
                    sys.path.insert(0, cand)
                break
        import calc_fees as _cf
        products = _cf.load_products()
        return _cf.find_product_key(name, products)
    except Exception:
        return None


def extract_super_funds(ff):
    """Extract individual super fund names and balances from the Fact Finder.

    Fund names sit in 0-indexed row 91 (= Excel row 92 = newsoatool's join_funds(92)),
    fund balances in 0-indexed row 93 (= Excel row 94, same as super_available_to_dependants).
    Both use Pattern B (values in odd columns, one fund per slot).

    Returns a list of dicts: [{name, balance, product_key}, ...] for each fund slot
    that has a non-empty name. product_key is resolved via find_product_key() from
    calc_fees.py (soft import — None when the import fails or no confident match).
    The total super balance is still computed separately as the sum of all balances.
    """
    if ff is None:
        return []
    funds = []
    for c in range(1, ff.shape[1], 2):
        try:
            name_raw = ff.iloc[91, c] if ff.shape[0] > 91 else None
            bal_raw  = ff.iloc[93, c] if ff.shape[0] > 93 else None
        except IndexError:
            break
        name = str(name_raw).strip() if name_raw is not None else ""
        if not name or name.lower() in ("nan", "none", ""):
            continue
        bal = safe_num(bal_raw)
        funds.append({
            "name":        name,
            "balance":     bal,
            "product_key": _try_resolve_product_key(name),
        })
    return funds


_UNPARTNERED = ("single", "divorced", "separated", "widow")


def single_no_dependants(ff, child_ages):
    """True only when the Fact Finder clearly shows no partner and no dependants:
    Marital Status (Excel row 45) is single/divorced/separated/widowed, "Do you have
    any dependants other than your spouse?" (Excel row 52) is No, and no child ages.
    Anything missing or unclear -> False (both covers keep the flat 5 years)."""
    if ff is None or child_ages:
        return False
    try:
        m_label, marital = str(ff.iloc[44, 0]).lower(), str(ff.iloc[44, 1]).strip().lower()
        d_label, deps = str(ff.iloc[51, 0]).lower(), str(ff.iloc[51, 1]).strip().lower()
    except Exception:
        return False
    if "marital" not in m_label or "dependants" not in d_label:
        return False
    return marital.startswith(_UNPARTNERED) and deps == "no"


_CHILD_DEP_RE = re.compile(r"\b(child|son|daughter|step-?son|step-?daughter)\b", re.IGNORECASE)


def extract_children_ages(ff):
    """Pattern C — extract child ages from dependants rows (54=type, 55=age).

    Matches specific relationship labels ("Son", "Daughter", "Stepson", ...) as
    well as the generic word "child" -- found 2026-09-16 on David Iacobucci: his
    Fact Finder records the dependant type as "Daughter " / "Son " (never the
    literal word "child"), so the old bare "child" in dep_type.lower() check
    silently found zero dependent children despite two being clearly recorded,
    understating the Life DIME need's child-raising component and causing the
    sole-provider/no-dependant integrity checks to fire on a false premise.

    2026-09-29 (Trang Le): int(float(age_val)) alone also rejects a clearly-
    answered free-text age ("13 years"), the same trap years_income_to_leave_
    family had -- her one dependent daughter was silently dropped entirely.
    A trailing-unit age now has its leading number extracted the same way."""
    children = []
    try:
        for c in range(1, ff.shape[1], 2):
            dep_type = str(ff.iloc[54, c]) if c < ff.shape[1] else ""
            if _CHILD_DEP_RE.search(dep_type):
                age_val = ff.iloc[55, c] if c < ff.shape[1] else None
                v = None
                try:
                    v = int(float(age_val))
                except Exception:
                    digits = re.sub(r"\D", "", str(age_val or ""))
                    if digits:
                        v = int(digits)
                if v and v > 0:
                    children.append(v)
    except Exception:
        pass
    return children


def main():
    argv = list(sys.argv)
    client_folder = None
    if "--client-folder" in argv:
        i = argv.index("--client-folder")
        if i + 1 >= len(argv):
            sys.exit("ERROR: --client-folder requires a path argument")
        client_folder = argv[i + 1]
        del argv[i:i + 2]

    if len(argv) < 2:
        sys.exit("Usage: extract_ff_inputs.py <path_to_ff.xlsx> [client_slug] "
                 "[--client-folder <path>]")

    xlsx_path = argv[1]
    client_slug = argv[2] if len(argv) > 2 else "client"

    os.makedirs(TEMP_DIR, exist_ok=True)

    # ── Load sheets ───────────────────────────────────────────────────────────
    ins = load_sheet(xlsx_path, "Insurance Inputs")
    ff  = load_sheet(xlsx_path, "Fact Finder")

    # Try alternative sheet names for Fact Finder
    if ff is None:
        for name in ["Type Here", "Fact Find", "FactFinder"]:
            ff = load_sheet(xlsx_path, name)
            if ff is not None:
                break

    if ins is None:
        sys.exit("ERROR: Could not find 'Insurance Inputs' sheet in the Fact Finder.")

    # Helper: read Insurance Inputs col B (index 1) at row r
    def ii(row):
        try:
            return ins.iloc[row, 1]
        except Exception:
            return None

    # ── Extract each field ────────────────────────────────────────────────────

    # Current age (row 1 of Insurance Inputs)
    age_val = ii(1)
    if is_numeric(age_val) and int(float(age_val)) > 0:
        current_age = int(float(age_val))
    else:
        # Fallback: DOB from FF row 14
        dob_raw = ff_pattern_a(ff, 14) if ff is not None else None
        current_age = parse_date_to_age(dob_raw) if dob_raw else None

    # Retirement age (row 2). >0 guard (2026-09-16, David Iacobucci): an Insurance
    # Inputs sheet that was never reviewed reads as a literal 0 here, which
    # is_numeric() alone can't tell apart from "the adviser actually entered
    # zero" -- but a retirement age of 0 is never a real answer, so treat it the
    # same as blank and fall back, matching current_age's existing >0 guard above.
    ret_val = ii(2)
    if is_numeric(ret_val) and int(float(ret_val)) > 0:
        retirement_age = int(float(ret_val))
    else:
        fb = ff_pattern_a(ff, 7) if ff is not None else None
        try:
            retirement_age = int(re.sub(r"\D", "", str(fb))) if fb else 60
        except Exception:
            retirement_age = 60

    # Annual gross income (row 3), tolerant of composite free text like
    # "$85,000 (Base salary + $50,000 Commissions)".
    gross_val = ii(3)
    income_from_freetext = False
    income_freetext_raw = None
    annual_gross, ft = parse_income(gross_val)
    if annual_gross > 0:
        if ft:
            income_from_freetext, income_freetext_raw = True, str(gross_val).strip()
    else:
        fb_income = ff_pattern_a(ff, 31) if ff is not None else None
        annual_gross, ft = parse_income(fb_income)
        if ft:
            income_from_freetext, income_freetext_raw = True, str(fb_income).strip()

    # Partner gross income (row 5). >0 guard (2026-09-23, Matthew Kerrigan): same
    # zero-vs-blank class of bug as retirement_age/outstanding_mortgage above -- an
    # Insurance Inputs sheet that was never reviewed reads as a literal 0 here, which
    # used to be trusted at face value, silently zeroing a real, non-zero partner
    # income recorded in the Fact Finder itself (his spouse's real $40,000 income was
    # zeroed this way, incorrectly zeroing partner_at too since that's gated on
    # partner_gross == 0). A partner gross income of exactly $0 is implausible for a
    # working spouse and is never a real answer on an unreviewed sheet, so treat it
    # the same as blank and fall back, matching annual_gross_income's existing guard.
    p_gross_val = ii(5)
    if is_numeric(p_gross_val) and safe_num(p_gross_val) > 0:
        partner_gross = safe_num(p_gross_val)
    else:
        partner_gross = safe_num(ff_pattern_a(ff, 48)) if ff is not None else 0.0

    # Partner AT income (row 6) — NEVER used if partner gross == 0 (LITO artefact)
    # We store it in the JSON but tag it so populate_inscalc.py knows the rule
    p_at_val = ii(6)
    if partner_gross == 0:
        partner_at = 0.0
    elif is_numeric(p_at_val):
        partner_at = safe_num(p_at_val)
    else:
        partner_at = 0.0  # fallback; soatool will derive from gross if needed

    # Years of income to leave family (row 7). 2026-09-02 (Workstream 6c): the SOP
    # default for a non-numeric/blank cell (a real-world shape: a paraplanner typing
    # "no" here, as happened for the Lange case) is 1 year, per inscalc/SKILL.md —
    # NOT 0, which the code previously fell back to silently, zeroing the Life
    # DIME's income-replacement component even when the client has dependants.
    def _leading_years(val):
        if is_numeric(val):
            return int(float(val))
        digits = re.sub(r"\D", "", str(val or ""))
        return int(digits) if digits else None

    # 2026-10-19 (Ethan Shaw, Reece Ferguson): Insurance Inputs B8 is the formula
    # ='Fact Finder'!B138, which is itself ='Type Here'!C117 -- so a question the
    # client left BLANK reads as 0 at every layer. Reading that 0 as an explicit
    # answer marked the field "not defaulted", so populate_inscalc.py wrote 0 into
    # the B64/B65 overrides and wiped out the v3.6 flat 5-year income replacement
    # (D6) for every client who skipped the question. Follow the formula chain to
    # the cell the client actually types into: if that is empty, the 0 is not an
    # answer -> defaulted -> B64/B65 left blank -> flat 5. A typed 0 stays explicit.
    years_income_defaulted = False
    yrs_val = ii(7)
    fb = ff_pattern_a(ff, 137) if ff is not None else None
    years_income = _leading_years(yrs_val)
    if years_income is None:
        years_income = _leading_years(fb)
    if years_income == 0 and _formula_source_blank(xlsx_path, "Insurance Inputs", "B8"):
        years_income = None
    if years_income is None:
        years_income = 1
        years_income_defaulted = True
    if years_income < 0:
        years_income = 0

    # Outstanding mortgage (row 8). >0 guard (2026-09-16, David Iacobucci): found
    # via a never-reviewed Insurance Inputs sheet (every row still at its 0
    # template default) silently taking precedence over the Fact Finder's real
    # $230,000 mortgage figure, understating his Life/TPD DIME need by exactly
    # that amount. A real $0 mortgage is rare but not impossible; on the very
    # small chance this masks a genuine zero, the Fact Finder itself would
    # almost certainly show $0/blank too, so the practical risk is negligible.
    mort_val = ii(8)
    if is_numeric(mort_val) and safe_num(mort_val) > 0:
        outstanding_mortgage = safe_num(mort_val)
    else:
        outstanding_mortgage = safe_num(ff_pattern_a(ff, 73)) if ff is not None else 0.0

    # Other debts (row 9) — Insurance Inputs is the primary source (adviser-entered
    # total). 2026-09-02 (Workstream 6b): other_debts is ALWAYS the sum of the Fact
    # Finder's own debt-bearing rows — personal loans (row 81, 0-idx 80) AND
    # investment property debt (row 77, 0-idx 76) — never the Insurance Inputs
    # manual cell. That manual cell used to be trusted as an "adviser-entered
    # total" that already included investment property debt whenever it held a
    # plain number — in practice a paraplanner typing "$40,000" there almost
    # always meant just the personal loan they had in front of them, not a
    # conscious grand total, and there was no way to tell the two apart. That
    # silently dropped a real client's $540,000 investment-property loan from
    # the whole needs calculation (the Lange production incident). The manual
    # cell is still recorded (as manual_other_debts_cell) so preflight can
    # compare it against the FF sum and REFUSE on a genuine disagreement — see
    # newsoatool preflight_client()'s debt-mismatch gate — but it is never used
    # for the calculation itself.
    personal_loans = ff_pattern_b_sum(ff, 80) if ff is not None else 0.0
    investment_property_debt = safe_num(ff_pattern_a(ff, 76)) if ff is not None else 0.0
    other_debts = personal_loans + investment_property_debt
    debt_val = ii(9)
    manual_other_debts_cell = safe_num(debt_val) if is_numeric(debt_val) else None

    # Super available to dependants (row 10) — TOTAL balance across all funds.
    # >0 guard (2026-09-16): same never-reviewed-sheet risk as retirement age and
    # mortgage above -- an adult employed client with genuinely $0 total super is
    # exceedingly rare, so a bare 0 here is almost always "never filled in."
    sup_val = ii(10)
    if is_numeric(sup_val) and safe_num(sup_val) > 0:
        super_available = safe_num(sup_val)
    else:
        super_available = ff_pattern_b_sum(ff, 93) if ff is not None else 0.0

    # Individual super fund detail — names (row 91, 0-indexed = Excel row 92) paired
    # with balances (row 93, 0-indexed = Excel row 94). Resolved to platform_fees.json
    # product keys where possible — matching the approach in the admin-fee fix
    # (find_product_key in calc_fees.py). None product_key = needs manual identification.
    super_funds = extract_super_funds(ff)

    # Liquid savings (row 11) — often "Yes" in FF; always fall back
    liq_ff = 0.0
    if ff is not None:
        liq_flag = ff_pattern_a(ff, 69)
        if str(liq_flag).strip().lower() == "no":
            liq_ff = 0.0
        else:
            liq_ff = safe_num(ff_pattern_a(ff, 70))
    liq_val = ii(11)
    if is_numeric(liq_val) and str(liq_val).strip().lower() not in ("yes", "no"):
        liquid_savings = safe_num(liq_val)
    else:
        liquid_savings = liq_ff

    # Child ages (rows 12-16)
    child_ages = []
    for slot_row in range(12, 17):
        val = ii(slot_row)
        if is_numeric(val):
            v = int(float(val))
            if v > 0:
                child_ages.append(v)
    if not child_ages and ff is not None:
        child_ages = extract_children_ages(ff)

    # Existing life cover retained (row 17) — 0 by default; group cover is replaced
    life_retained_val = ii(17)
    # Manual entry row 27 of Insurance Inputs (0-indexed=27) — check for explicit retention note
    manual_life_note = str(ii(27) or "").strip()
    if "retain" in manual_life_note.lower() and is_numeric(life_retained_val):
        existing_life_cover = safe_num(life_retained_val)
    else:
        existing_life_cover = 0.0

    # Existing TPD inside super retained (row 18) — 0 by default
    existing_tpd_inside = 0.0

    # Existing TPD outside super (row 19)
    tpd_out_val = ii(19)
    if is_numeric(tpd_out_val):
        existing_tpd_outside = safe_num(tpd_out_val)
    else:
        fb = ff_pattern_a(ff, 134) if ff is not None else None
        existing_tpd_outside = safe_num(fb) if is_numeric(fb) else 0.0

    # Existing monthly IP benefit retained (row 20)
    ip_val = ii(20)
    if is_numeric(ip_val):
        existing_ip_monthly = safe_num(ip_val)
    else:
        fb_ip = ff_pattern_b_sum(ff, 103) if ff is not None else 0.0
        existing_ip_monthly = 0.0 if fb_ip == 0 else fb_ip

    # Weeks sick leave (row 21) — see parse_sick_leave() above.
    sick_val = ii(21)
    sick_raw, sick_unit = parse_sick_leave(sick_val)
    if sick_raw == 0.0 and ff is not None:
        fb = ff_pattern_a(ff, 138)
        sick_raw, sick_unit = parse_sick_leave(fb)
    sick_converted_from_hours = False
    sick_converted_from_days = False
    sick_converted_from_months = False
    if sick_unit == "hours":
        sick_converted_from_hours = True
        weeks_sick_leave = sick_raw / 38
    elif sick_unit == "days":
        sick_converted_from_days = True
        weeks_sick_leave = sick_raw / 5   # standard 5-day working week
    elif sick_unit == "months":
        sick_converted_from_months = True
        weeks_sick_leave = sick_raw * 52 / 12
    elif sick_unit == "weeks":
        weeks_sick_leave = sick_raw
    else:
        sick_converted_from_hours = sick_raw > 52
        weeks_sick_leave = sick_raw / 38 if sick_converted_from_hours else sick_raw

    # Existing trauma cover (row 22)
    trauma_val = ii(22)
    if is_numeric(trauma_val):
        existing_trauma = safe_num(trauma_val)
    else:
        fb = ff_pattern_a(ff, 136) if ff is not None else None
        existing_trauma = 0.0 if str(fb).strip().lower() in ("no", "", "nan", "none") else safe_num(fb)

    # Spare income per month — always read directly from Fact Finder B42 (0-indexed row 41).
    # The Insurance Inputs sheet row 23 contains "Monthly living expenses during recovery" in
    # current FF templates, NOT spare income — reading it caused wrong values to be used.
    spare_income = safe_num(ff_pattern_a(ff, 41)) if ff is not None else 0.0  # FF row 41 (0-idx) = Excel B42

    # Manual entry fields — rows 26-28 of Insurance Inputs sheet (0-indexed).
    # Layout: col 0 = type label ("Life:"/"TPD:"/"IP:"), col 1 = field description, col 2 = adviser-entered value.
    # Must read col 2 (index 2), not col 1 which is the description text.
    def ii_manual(row):
        try:
            return ins.iloc[row, 2]
        except Exception:
            return None

    manual_life_note  = str(ii_manual(26) or "").strip()  # Row 26: life retention note
    ip_benefit_period = str(ii_manual(27) or "").strip()  # Row 27: IP benefit period
    ip_waiting_period = str(ii_manual(28) or "").strip()  # Row 28: IP waiting period

    # 2026-09-02 (Workstream 6c): a blank/unconfirmed IP benefit period must NEVER
    # silently default to "To age 65" — inscalc/SKILL.md's Step 2 guard says so
    # explicitly, but the code here previously did exactly that. "To age 65" zeroes
    # the TPD Method-1 income component (see populate_inscalc.py) — silently
    # assuming it when the adviser hasn't actually confirmed it risks materially
    # under-insuring a client for permanent disability. "NOT CONFIRMED" is rendered
    # in the draft as an orange adviser-sign-off flag instead (see
    # newsoatool/soatool.py's IP-benefit-period rendering).
    ip_benefit_period_confirmed = bool(
        ip_benefit_period and ip_benefit_period.lower() not in ("nan", "none", "")
    )
    if not ip_benefit_period_confirmed:
        ip_benefit_period = "NOT CONFIRMED"

    # ── Build output JSON ─────────────────────────────────────────────────────
    output = {
        "meta": {
            "ff_path": xlsx_path,
            "extracted_at": datetime.datetime.now().isoformat(timespec="seconds"),
        },
        "inputs": {
            "current_age":              current_age,
            "retirement_age":           retirement_age,
            "annual_gross_income":      annual_gross,
            "partner_gross_income":     partner_gross,
            "partner_at_income":        partner_at,
            "years_income_to_leave_family": years_income,
            "outstanding_mortgage":     outstanding_mortgage,
            "other_debts":              other_debts,
            "investment_property_debt": investment_property_debt,
            "manual_other_debts_cell":  manual_other_debts_cell,
            "super_available_to_dependants": super_available,
            "super_funds":              super_funds,
            "liquid_savings":           liquid_savings,
            "children_ages":            child_ages,
            "existing_life_cover":      existing_life_cover,
            "existing_tpd_inside_super": existing_tpd_inside,
            "existing_tpd_outside_super": existing_tpd_outside,
            "existing_ip_monthly":      existing_ip_monthly,
            "weeks_sick_leave":         round(weeks_sick_leave, 2),
            "existing_trauma_cover":    existing_trauma,
            "spare_income_monthly":     spare_income,
            "ip_benefit_period":        ip_benefit_period,
            "ip_waiting_period_manual": ip_waiting_period,
            "manual_life_retention_note": manual_life_note,
        },
        "flags": {
            "other_debts_flagged": other_debts > 0,
            "years_income_to_leave_family_defaulted": years_income_defaulted,
            "ip_benefit_period_confirmed": ip_benefit_period_confirmed,
            "manual_other_debts_cell_mismatch": (
                manual_other_debts_cell is not None
                and abs(manual_other_debts_cell - other_debts) > 1
            ),
            "partner_at_zeroed_lito": partner_gross == 0,
            "sick_leave_converted_from_hours": sick_converted_from_hours,
            "sick_leave_converted_from_days": sick_converted_from_days,
            "sick_leave_converted_from_months": sick_converted_from_months,
            "income_from_freetext": income_from_freetext,
            "income_freetext_raw": income_freetext_raw,
            "super_funds_unresolved": any(
                f.get("product_key") is None for f in super_funds
            ) if super_funds else False,
        }
    }

    # Apply adviser overrides (Brightly/overrides.json) — the ONE place a hand
    # correction lives, so a re-run never reverts it (Workstream 6d). Every
    # applied override is recorded (field, override value, who/date/reason) so
    # it's visible in this output, not silently substituted.
    overrides = overrides_by_field(load_overrides(client_folder))
    applied = []
    for field in _OVERRIDABLE_FIELDS:
        if field in overrides:
            entry = overrides[field]
            output["inputs"][field] = entry["value"]
            applied.append({"field": field, "value": entry["value"],
                            "who": entry.get("who"), "date": entry.get("date"),
                            "reason": entry.get("reason")})
    output["overrides_applied"] = applied

    # Default TPD's income-replacement-years to match Life's (same concept, same
    # client-specific reason -- e.g. no dependants) unless the paraplanner has
    # explicitly set a DIFFERENT value for TPD via overrides.json. Without this,
    # TPD silently falls back to the calculator's raw Years-to-Retirement
    # multiplier even when Life was correctly zeroed for "no dependants" --
    # the same over-insurance defect class fixed for Life by the 2026-09-14
    # v3.1 DIME fix (Casey Carrow, Devon Dunmore) — now guarded for TPD too by the
    # default below (belt-and-braces alongside validate_inscalc.py's V13 gate).
    # See inscalc/SKILL.md "Respecting adviser/KYC overrides".
    if "tpd_income_replacement_years" not in overrides:
        output["inputs"]["tpd_income_replacement_years"] = output["inputs"]["years_income_to_leave_family"]
        output["flags"]["tpd_income_replacement_years_defaulted_from_life"] = True
    else:
        output["flags"]["tpd_income_replacement_years_defaulted_from_life"] = False

    # 2026-10-19 (Ethan Shaw): for a single client with no dependants, the flat
    # 5 years of income replacement applies to TPD only -- there is no one to
    # leave income to on death, but they still need income if disabled. Life gets
    # 0 years of its own; extract_results.py then lifts Life to the TPD figure,
    # because linked TPD cannot exceed Life. Only when the years were not set
    # explicitly (an adviser/client figure always wins).
    is_single_no_deps = single_no_dependants(ff, child_ages)
    life_zeroed = (is_single_no_deps and years_income_defaulted
                   and "years_income_to_leave_family" not in overrides)
    output["flags"]["single_no_dependants"] = is_single_no_deps
    output["flags"]["life_income_replacement_zeroed_single_no_dependants"] = life_zeroed
    if life_zeroed:
        output["inputs"]["years_income_to_leave_family"] = 0

    out_path = os.path.join(TEMP_DIR, f"{client_slug}_ff_inputs.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(output, f, indent=2, ensure_ascii=False)

    print(json.dumps(output, indent=2, ensure_ascii=False))
    print(f"\n✓ Saved to {out_path}", file=sys.stderr)

    # Also land a copy in the client folder's Brightly/ directory (same convention as
    # extract_results.py's "<Client Full Name>_inscalc.json"), independent of whether
    # recalculation/extraction later succeeds. Without this, a client whose calculator
    # hits the F-08 hard-stop (unrecalculated workbook) never gets ANY inputs snapshot
    # landed at all — extract_results.py only writes its output (which embeds the same
    # inputs dict) on success — so preflight has nothing to reconcile debts against for
    # exactly the clients most likely to have a data problem worth catching.
    if client_folder:
        brightly_dir = os.path.join(client_folder, "Brightly")
        os.makedirs(brightly_dir, exist_ok=True)
        display_name = client_slug.replace("_", " ")
        landed_path = os.path.join(brightly_dir, f"{display_name}_ff_inputs.json")
        part_path = landed_path + ".part"
        with open(part_path, "w", encoding="utf-8") as f:
            json.dump(output, f, indent=2, ensure_ascii=False)
        os.replace(part_path, landed_path)
        print(f"✓ Also landed to client folder: {landed_path}", file=sys.stderr)

    # Flag other_debts for adviser confirmation
    if other_debts > 0:
        print(
            f"\n⚠️  Other debts of ${other_debts:,.0f} found in the Fact Finder. "
            "Confirm with adviser whether to include in the insurance needs calculation.",
            file=sys.stderr
        )

    # Flag the years-income-to-leave-family SOP default (Workstream 6c) — logged so
    # it's visible in the run output, not just buried in the JSON.
    if years_income_defaulted:
        print(
            f"\n⚠️  'Years of income to leave your family' was blank/non-numeric — "
            f"left the override cells blank so the calculator's flat 5-year income "
            f"replacement (v3.6 D6) applies.",
            file=sys.stderr
        )

    # Flag free-text income so the adviser confirms the intended gross
    if income_from_freetext:
        print(
            f"\n⚠️  Gross income was entered as free text ({income_freetext_raw!r}). "
            f"Parsed as ${annual_gross:,.0f} (sum of the dollar figures found) — "
            "confirm the intended gross with the adviser before relying on the IP/Life results.",
            file=sys.stderr
        )


    # Flag any super funds whose product_key could not be resolved. These will need
    # manual identification before the fee comparison table can be populated —
    # matching the admin-fee fix where an unresolved fund triggers a manual prompt
    # rather than silently using wrong/zeroed figures.
    unresolved = [f["name"] for f in output["inputs"]["super_funds"]
                  if f.get("product_key") is None]
    if unresolved:
        print(
            "\n⚠️  Super fund(s) not matched to a platform_fees.json product key: "
            + ", ".join(repr(n) for n in unresolved) + ". "
            "The fee comparison table will need manual completion for these funds. "
            "Check the fund name matches a key in platform_fees.json or add it there.",
            file=sys.stderr
        )


if __name__ == "__main__":
    main()
