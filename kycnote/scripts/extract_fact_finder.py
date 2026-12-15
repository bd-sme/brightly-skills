import sys, json, zipfile, posixpath, xml.etree.ElementTree as ET, datetime

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

def parse_date(serial):
    try:
        n = float(serial)
        if n > 1:
            d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))
            return d.strftime("%d %B %Y")
    except Exception:
        pass
    return str(serial)

def extract_xlsx(path):
    shared = []
    with zipfile.ZipFile(path) as z:
        if "xl/sharedStrings.xml" in z.namelist():
            with z.open("xl/sharedStrings.xml") as f:
                tree = ET.parse(f)
            for si in tree.getroot().iter(f"{{{NS}}}si"):
                texts = [t.text or "" for t in si.iter(f"{{{NS}}}t")]
                shared.append("".join(texts))
        with z.open("xl/workbook.xml") as f:
            wb = ET.parse(f)
        sheets = {}
        for sheet in wb.getroot().iter(f"{{{NS}}}sheet"):
            rid = sheet.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            sheets[rid] = sheet.get("name")
        rels = {}
        if "xl/_rels/workbook.xml.rels" in z.namelist():
            with z.open("xl/_rels/workbook.xml.rels") as f:
                reltree = ET.parse(f)
            for rel in reltree.getroot():
                rels[rel.get("Id")] = rel.get("Target")
        rows_by_sheet = {}
        for rid, name in sheets.items():
            target = rels.get(rid, "")
            # Relationship Targets are package-relative to the .rels file's own folder
            # (xl/_rels/ -> so relative to xl/), UNLESS they start with "/", which marks
            # a package-ABSOLUTE path (e.g. "/xl/worksheets/sheet1.xml") — openpyxl
            # writes absolute targets by default, real Excel writes relative ones.
            # Naively prepending "xl/" to an absolute target produces the malformed
            # "xl//xl/worksheets/sheet1.xml", matching nothing in the zip, so every
            # sheet would silently come back empty. Normalise both forms the same way.
            if target.startswith("/"):
                sp = target.lstrip("/")
            else:
                sp = posixpath.normpath("xl/" + target)
            if sp not in z.namelist():
                continue
            with z.open(sp) as f:
                stree = ET.parse(f)
            rows = []
            for row in stree.getroot().iter(f"{{{NS}}}row"):
                cells = []
                for c in row:
                    t = c.get("t", "")
                    if t == "inlineStr":
                        # openpyxl's default text-cell format: <c t="inlineStr"><is><t>..
                        # </t></is></c> — no <v> at all, value lives under <is>. Real
                        # Excel-authored files use the shared-strings table (t="s") instead;
                        # both forms occur in the wild, so support both explicitly.
                        is_el = c.find(f"{{{NS}}}is")
                        if is_el is not None:
                            cells.append("".join(t_el.text or "" for t_el in is_el.iter(f"{{{NS}}}t")))
                        else:
                            cells.append("")
                        continue
                    v_el = c.find(f"{{{NS}}}v")
                    if v_el is None:
                        cells.append("")
                        continue
                    if t == "s":
                        cells.append(shared[int(v_el.text)] if v_el.text else "")
                    else:
                        cells.append(v_el.text or "")
                rows.append(cells)
            rows_by_sheet[name] = rows
    return rows_by_sheet

# --- Type Here helpers (col 1 = field, col 2 = value) ---

def gf(rows, field_name):
    for row in rows:
        if len(row) > 2 and row[1].strip().lower() == field_name.strip().lower():
            return row[2].strip() if row[2] else ""
    return ""

def gfc(rows, keyword):
    kw = keyword.lower()
    for row in rows:
        if len(row) > 2 and kw in row[1].lower():
            return row[2].strip() if row[2] else ""
    return ""

# --- Fact Finder sheet helpers (col 0 = question, col 1 = response, col 2 = further comments) ---

def ff_gf(rows, keyword):
    """Get response from Fact Finder sheet by keyword match on question."""
    kw = keyword.lower()
    for row in rows:
        if len(row) > 1 and kw in row[0].lower():
            return row[1].strip() if row[1] else ""
    return ""

def ff_comment(rows, keyword):
    """Get further comments from Fact Finder sheet by keyword match on question."""
    kw = keyword.lower()
    for row in rows:
        if len(row) > 2 and kw in row[0].lower():
            return row[2].strip() if row[2] else ""
    return ""

# --- Fund extraction (Type Here) ---

def extract_funds(rows):
    fund_fields = [
        "Client Full Name According to the Fund", "Super Name", "Account Balance",
        "Investment Name", "Fund ABN", "Member Number", "USI", "Life insurance",
        "TPD insurance", "Income protection (Per month)", "Income protection (per month)",
        "Wait Period", "Benefit Period", "How much are the premiums (p.a)?",
        "Default or Medically Underwritten?", "Is there insurance paid by this super fund?",
        "Currently have a binding or non-binding death nomination?",
        "5 Year Rolling Average net of fees", "% of defensive assets?",
        "Receiving contributions?", "Fund Type (Accumulation/Defined Benefit)",
    ]
    entries = []
    for row in rows:
        if len(row) > 2 and row[1].strip() in fund_fields:
            entries.append({
                "field": row[1].strip(),
                "values": [row[i].strip() if i < len(row) else "" for i in range(2, 7)]
            })
    funds = []
    for i in range(5):
        fund = {}
        for e in entries:
            val = e["values"][i]
            if val:
                fund[e["field"]] = val
        if fund.get("Super Name") or fund.get("Account Balance"):
            funds.append(fund)
    return funds

# --- Dependant extraction (Type Here) ---

def extract_deps(rows):
    deps = []
    for row in rows:
        if len(row) > 2 and "Why are they dependent on you?" in row[1]:
            for i in range(2, 7):
                val = row[i].strip() if i < len(row) else ""
                if val:
                    deps.append({"reason": val})
        if len(row) > 2 and "What are the ages of your dependents?" in row[1]:
            for i, dep in enumerate(deps):
                val = row[2 + i].strip() if (2 + i) < len(row) else ""
                dep["age"] = val
    return deps

# --- Other assets extraction (Type Here) ---

def extract_other_assets(rows):
    assets = []
    names = []
    values = []
    for row in rows:
        if len(row) > 2 and "Other asset (over approx. $5,000) name" in row[1]:
            names = [row[i].strip() for i in range(2, 7) if i < len(row) and row[i].strip()]
        if len(row) > 2 and "Other asset value" in row[1]:
            values = [row[i].strip() for i in range(2, 7) if i < len(row) and row[i].strip()]
    for i, name in enumerate(names):
        asset = {"name": name}
        if i < len(values):
            asset["value"] = values[i]
        assets.append(asset)
    return assets

# --- Beneficiary extraction (Type Here) ---

def extract_beneficiaries(rows):
    bens = []
    names, relationships, shares = [], [], []
    for row in rows:
        if len(row) > 2 and row[1].strip() == "Name of who you want (if any) to get your super if you pass.":
            names = [row[i].strip() for i in range(2, 7) if i < len(row) and row[i].strip()]
        if len(row) > 2 and row[1].strip() == "Relationship":
            relationships = [row[i].strip() for i in range(2, 7) if i < len(row) and row[i].strip()]
        if len(row) > 2 and row[1].strip() == "Share":
            shares = [row[i].strip() for i in range(2, 7) if i < len(row) and row[i].strip()]
    for i, name in enumerate(names):
        ben = {"name": name}
        if i < len(relationships):
            ben["relationship"] = relationships[i]
        if i < len(shares):
            try:
                ben["share_pct"] = f"{float(shares[i]) * 100:.0f}%"
            except Exception:
                ben["share_pct"] = shares[i]
        bens.append(ben)
    return bens

def main(path):
    # OneDrive "Files On-Demand": the .xlsx may be a cloud-only placeholder that
    # appears in listings but whose bytes are not local, so zipfile fails/EDEADLKs.
    # Force it local before reading (best-effort; never blocks on failure).
    try:
        import os
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from onedrive_hydrate import ensure_hydrated
        if not ensure_hydrated(path, min_bytes=1024):
            print(f"⚠️  Fact Finder is cloud-only (OneDrive sync pending): {path}\n"
                  f"    Open it once in Excel to force a download, or pin its folder to "
                  f"'Always keep on this device', then re-run.", file=sys.stderr)
    except Exception:
        pass
    sheets = extract_xlsx(path)
    rows = sheets.get("Type Here", [])
    rows_ff = sheets.get("Fact Finder", [])
    rows_rp = sheets.get("Risk Profile", [])

    # --- Core structured fields (Type Here) ---
    data = {
        "title":                gf(rows, "Title"),
        "first_name":           gf(rows, "First Name"),
        "middle_names":         gf(rows, "Middle Names"),
        "last_name":            gf(rows, "Last Name"),
        "dob":                  parse_date(gf(rows, "Date of Birth")),
        "address":              gf(rows, "Home Address"),
        "suburb":               gf(rows, "Suburb"),
        "state":                gf(rows, "State"),
        "postcode":             gf(rows, "P/code"),
        "preferred_contact":    gf(rows, "Preferred Contact method"),
        "job_title":            gf(rows, "Job Title"),
        "occupation":           gf(rows, "Occupation"),
        "employer":             gf(rows, "Employer"),
        "employment_status":    gf(rows, "Employment Status"),
        "years_in_job":         gf(rows, "How long have you been doing this job (years)?"),
        "previous_occupation":  gfc(rows, "previous occupation"),
        "education_certs":      gfc(rows, "Education or Certifications"),
        "manual_labour":        gfc(rows, "Do you do any manual labour"),
        "gross_income_pa":      gf(rows, "Gross Income p.a $ [note: don't include investment income]"),
        "sgc_percentage":       gf(rows, "SGC Percentage % (12% default)"),
        "salary_sacrifice_pa":  gf(rows, "Salary sacrifice p.a. $"),
        "hazardous_work":       gf(rows, "Work with hazardous materials or heights above 3m?"),
        "super_age_access":     gf(rows, "Age they want to access their super?"),
        "spare_income":         gf(rows, "Do you have money left over at the end of each pay cycle?"),
        "spare_income_amount":  gf(rows, "IF spare income - how much per month?"),
        "funds":                extract_funds(rows),
        "primary_residence_owned": gf(rows, "Primary Residence"),
        "primary_residence_value": gf(rows, "Value"),
        "primary_residence_debt":  gf(rows, "Debt Remaining"),
        "other_assets":         extract_other_assets(rows),
        "liquid_assets":        gf(rows, "Do you have liquid assets such as cash and shares?"),
        "liquid_assets_amount": gf(rows, "If yes - what is the approximate amount?"),
        "bankruptcy":           gf(rows, "Have you been bankrupt in the last 7 years?"),
        "marital_status":       gf(rows, "Marital Status"),
        "spouse_name":          gf(rows, "Spouse Name"),
        "spouse_occupation":    gf(rows, "Occupation of spouse"),
        "spouse_income":        gf(rows, "Income of spouse (P.A)"),
        "spouse_super":         gf(rows, "Total balance of spouse's super"),
        "dependants":           extract_deps(rows),
        "will":                 gf(rows, "Do you have a will?"),
        "beneficiaries":        extract_beneficiaries(rows),
        "height_cm":            gf(rows, "Alternatively - Approx. Height (cm)"),
        "weight_kg":            gf(rows, "Alternatively - Approx. Weight (kg)"),
        "smokes":               gf(rows, "Have you smoked in the last 12 months?"),
        "significant_health":   gf(rows, "Significant health issues or injuries? (i.e. Anything that has or could impact insurance)"),
        "pending_medical_tests": gfc(rows, "significant medical tests or results that you're waiting on"),
        "upcoming_procedure":   gfc(rows, "upcoming medical procedure"),
        "active_insurance_claim": gf(rows, "Are you currently on a personal insurance claim?"),
        "prior_insurance_claim":  gfc(rows, "claim (successful or not) in last 5 years"),
        "external_life_insurance": gfc(rows, "existing life insurance outside superannuation"),
        "external_ip_insurance":   gfc(rows, "existing IP insurance outside superannuation"),

        # --- Qualitative / open-ended (Type Here) ---
        "goal_retirement_vision":   gfc(rows, "ideal retirement"),
        "retirement_plan_if_short": gfc(rows, "don't have enough money to retire"),
        "investing_preferences":    gfc(rows, "preferences you have about investing"),
        "investment_freedom":       gfc(rows, "more freedom with your ability to invest"),
        "additional_comments":      gf(rows, "Additional Comments"),

        # --- From Fact Finder sheet ---
        "what_got_you_thinking":    ff_gf(rows_ff, "What got you thinking about your Super"),
        "super_priorities":         ff_gf(rows_ff, "What are you wanting to prioritise with your Super"),
        "ff_super_access_age":      ff_gf(rows_ff, "What age do you want to access your super"),
        "ff_retire_age":            ff_gf(rows_ff, "If different to above, what age do you want to retire"),

        # --- Meta ---
        "kyc_adviser":              gf(rows, "KYC Adviser"),
        "fact_find_completed_by":   gf(rows, "Fact Find Completed By"),
        "fact_find_date":           parse_date(gf(rows, "Date Fact Find Completed")),
    }

    # Build full name
    parts = [data["first_name"], data["middle_names"], data["last_name"]]
    data["full_name"] = " ".join(p for p in parts if p)

    # Excel stores blank text cells as "0" — strip these from qualitative fields
    qualitative_keys = [
        "what_got_you_thinking", "super_priorities", "ff_retire_age",
        "goal_retirement_vision", "retirement_plan_if_short",
        "investing_preferences", "investment_freedom", "previous_occupation",
        "salary_sacrifice_pa", "spare_income_amount",
    ]
    for k in qualitative_keys:
        if data.get(k) == "0":
            data[k] = ""

    # Backwards-compat alias
    data["beneficiary_name"] = data["beneficiaries"][0]["name"] if data["beneficiaries"] else ""
    data["beneficiary_relationship"] = data["beneficiaries"][0]["relationship"] if data["beneficiaries"] else ""

    # --- Risk Profile sheet answers (if filled) ---
    rp_answers = {}
    rp_questions = [
        ("q1", "What did you do with your super during the last big market downturn"),
        ("q2", "Why did you respond to the market crash"),
        ("q3", "how comfortable"),
        ("q4", "How much experience do you have with investing"),
        ("q5", "70% growth assets"),
        ("q6", "how long do you think you could maintain"),
    ]
    for key, kw in rp_questions:
        kw_l = kw.lower()
        for row in rows_rp:
            if len(row) > 1 and kw_l in row[0].lower() and row[1].strip() and row[1].strip() not in ("0", "Response"):
                rp_answers[key] = row[1].strip()
                break
    if rp_answers:
        data["risk_profile_sheet_answers"] = rp_answers

    print(json.dumps(data, indent=2, ensure_ascii=False))

if __name__ == "__main__":
    main(sys.argv[1])
