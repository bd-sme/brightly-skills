---
name: inscalc
description: >
  Runs the Insurance Needs Analysis Calculator for a Brightday client. Reads their Fact Finder spreadsheet and optionally their KYC File Note, populates the Insurance Needs Calculator template, recalculates it, extracts cover recommendations for Life, TPD, Income Protection and Trauma, and saves both the filled calculator and a results JSON to the client's SharePoint folder. The results JSON feeds directly into the soatool skill to auto-populate the Needs Analysis section of the SOA.

  Every run produces two parallel strategies: Strategy A (Comprehensive — full needs, always the recommended strategy) and Strategy B (Price-Sensitive Alternative — total debts plus a $50,000 buffer, less the client's existing assets (including super) and existing cover, always floored at total debts, always shown as an alternative even when not recommended). Strategy B replaces the previous Method 1 vs Method 2 comparison in the client-facing output.

  Triggered automatically by the kycnote skill once a KYC File Note is successfully generated — no user prompt needed in that flow.

  Also triggered manually on any of: "run inscalc for [client]", "run inscalc on [client]", "do the insurance needs analysis for [client]", "inscalc [client]", "run the insurance calculator for [client]", "update the insurance needs calculator for [client]", "redo the inscalc for [client]".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
---

# inscalc — Insurance Needs Analysis Calculator

Populates and runs the Insurance Needs Analysis Calculator from a Fact Finder, extracts Life / TPD / IP / Trauma cover recommendations, and produces a results JSON for the soatool skill to insert into the SOA.

Scripts live at: `~/.openclaw/workspace/skills/inscalc/scripts/`

---

## Business context

- Adviser: Thomas Strmecki (Tom)
- Firm: Brightday (never "Bright Day" or "BrightDay")
- Calculator template: `Insurance Needs Calculator v3.6` — stored in the Templates folder on OneDrive (the underlying single-sheet Fact Finder / Strategy A-B-C architecture is unchanged from v3.1 — v3.2 through v3.6 are formula/scope/layout fixes and additive features, not redesigns; comments elsewhere referring to "v3.1" describe that shared architecture, not a stale filename). v3.3 fixed a mortgage double-count in Life's DIME "D" component. v3.4 stopped Strategy A netting off super. v3.5 added Strategy C (self-insurance alternative) — see below. **v3.6 (2026-09-18) changes**, all by Tom: (1) the mortgage **balance** moved out of the Debts block into `Fact Finder!B17` (Life!B5 / TPD!B3 now read it; `B25` is left empty); (2) income replacement is now a **flat per-client figure defaulting to 5 years** (`Fact Finder!D6`, "set as 5 for all clients") — no more years-to-retirement multiple; (3) a new **$25k Funeral / End-of-Life** line on Life; (4) the Life sum-insured row shifted down one (now Life row 13); (5) **Life Strategy A now nets off Total Assets *including* super** (`Fact Finder!B37`, label "Less: Total Assets (incl. Super)") — this **reverses** the v3.4 behaviour and reduces recommended Life cover. **Confirmed intended by Tom (2026-09-18).** TPD continues to net non-super assets only (Cash + Investments + Other).
- All income inputs to the calculator are **gross (before tax)**. Tax is calculated automatically using 2025-26 ATO rates.
- The calculator has four cover tabs: Life Insurance, TPD Insurance, Income Protection, Trauma Insurance. Life and TPD show **three** columns (Strategy A, B, C); IP and Trauma show two (A, B — Strategy C does not apply to either).
- **Strategy A** is always the recommendation: Life = DIME method (+ flat income-replacement years + $25k funeral); TPD = Needs Checklist; IP = 70% gross, sick-leave waiting period (sick days ÷ 5 = weeks → calendar days → nearest standard option, e.g. 40 days = 8 wks = 56 cal → 60 days), to age 65; Trauma = Recovery Cost method. **Life** nets off Total Assets **including super** and existing cover (v3.6). **TPD** nets off cash/investments/other liquid assets **excluding super** and existing cover.
- **Strategy B** is always shown as the price-sensitive alternative: Life/TPD = total debts + $50k, less existing assets (incl. super) and existing cover, floored at total debts (linked between Life and TPD); IP = same benefit, 90-day wait, 2-year benefit period; Trauma = deferred. Never the recommendation — always shown alongside A so the client can see the gap.
- **Strategy C — Self-Insurance Alternative** (Life/TPD only, added 2026-09-16): `MAX(TotalDebts, TotalDebts + $50,000 − ExistingCover)` — total debts plus a $50k buffer, **ignoring super and other assets entirely** (unlike both A and B). Exists for a real niche cohort: an asset-rich, low-debt client where Strategy A has fallen to or below Strategy B, because Strategy B's own asset offset has eroded its $50k buffer down to bare debts, leaving nothing meaningful to actually offer. Strategy C gives this cohort a real baseline policy. **Only surfaced when triggered** (`strategy_c_self_insurance.triggered` = true, i.e. Strategy A ≤ Strategy B for that cover) — for every other client it's computed but not shown, and the SOA table/placeholders stay silent about it. See Step 5.5's `V14_SELF_INSURANCE_SCENARIO` gate.
- inscalc output feeds directly into soatool via the `inscalc_output` config key — soatool uses it to populate `{{InsuranceNeedsAnalysis}}` in the SOA.

---

## Step 0 — File discovery

**When called automatically from kycnote**, the Fact Finder path, KYC File Note path, and client name are passed in directly — skip this step entirely and proceed to Step 1.

**When triggered manually** with a client name, find files automatically before doing anything else.

### Calculator template

The blank calculator template lives here:

```
~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Admin ( Do Not Touch )/Templates/SOA Tables (Needs analysis is here)/Insurance Needs Calculator v3.6.xlsx
```

Use that exact path. If the file is not found there, fall back to searching for `Insurance Needs Calculator*.xlsx` **directly in that `SOA Tables (Needs analysis is here)/` folder** (not the `Archive/` subfolder, which holds superseded versions) — **exclude any file whose name contains `_backup`** — and use the most recently modified match. The scripts' cell map is specific to the v3.6 layout; if a newer version appears, re-verify the map against the cover-sheet cross-references before trusting the output.

If still not found, ask the user for the path.

### Client SharePoint folder

Search for the client folder under either `Current Clients/` or `New Business Clients/` in the OneDrive Client Folders root (`~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/`). Use a case-insensitive partial match on surname or first name.

- If no folder matches: tell the user and ask for the folder path.
- If multiple folders match: list them and ask which client.

### Fact Finder

Look inside the client's `Fact Finder\` subfolder for a `.xlsx` file. The Fact Finder must have a sheet named **`Insurance Inputs`** — this is the pre-structured input sheet that maps directly to the calculator.

If there is no `Fact Finder\` subfolder, search the BDM OneDrive fact finders folder.

### KYC File Note (optional)

Look for a `.docx` file in the root of the client's SharePoint folder matching `*KYC File Note.docx`. If found, it provides the IP benefit period and waiting period to pre-fill the calculator's manual entry fields.

### Output paths

```
[ClientFolder]/Brightly/Insurance Needs Calculator - [Client Full Name].xlsx   ← filled calculator
[ClientFolder]/Brightly/[Client Full Name]_inscalc.json                        ← results JSON for soatool
```

Create the `Brightly/` subfolder if it does not exist.

---

## Step 0.5 — Join the shared run queue

Before any of the real work below (LibreOffice recalculation, writing into the
OneDrive-synced tree), join the cross-skill queue so this run doesn't collide
with a concurrent kycnote/newsoatool/soatool/client-fee-comparison run on the
same machine:

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --begin inscalc
```

This blocks until it's this run's turn, printing an immediate "Brightly is
starting on this now" or a queue position + rough ETA — relay that line to the
user as-is. Keep the printed `TOKEN: ...` value — Step 6.5 needs it.

⚠️ **Release the slot before Step 7 (soatool integration), not after.**
newsoatool/soatool join this same queue themselves — if inscalc is still
holding its slot when it hands off to soatool, soatool's own `--begin` blocks
forever waiting for a slot inscalc won't free until soatool finishes. See
Step 6.5.

---

## Step 1 — Extract Fact Finder inputs

```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/extract_ff_inputs.py "<path_to_ff.xlsx>" "<Client Full Name with underscores>" --client-folder "<client_folder_root>"
```

This reads the FF's **`Insurance Inputs`** sheet (rows 0–29, columns A and B) and outputs a JSON file:

```
/tmp/inscalc_temp/[client]_ff_inputs.json
```

**Always pass `--client-folder`.** It additionally lands the same inputs snapshot at
`[ClientFolder]/Brightly/[Client Full Name]_ff_inputs.json` — independent of whether
the later recalculation/extraction steps succeed. This matters specifically when they
don't: if the F-08 hard-stop fires (Step 4, unrecalculated workbook), `extract_results.py`
exits before writing anything, so without this step nothing lands in the client folder at
all and soatool's preflight has no way to verify which debts/inputs actually reached the
calculator for that client. With it, `[Client Full Name]_ff_inputs.json` is always present
once Step 1 has run, letting preflight reconcile it against the Fact Finder regardless of
how later steps go.

### Insurance Inputs sheet → calculator field mapping

The FF `Insurance Inputs` sheet is the structured input source `extract_ff_inputs.py` reads (column B, index 1). Its rows map to the extracted JSON fields below; `populate_inscalc.py` then writes those fields into the calculator's `Fact Finder` sheet at the coordinates in its `FF_CELLS` map (v3.6-specific — the calculator no longer mirrors the Insurance Inputs row order 1:1, e.g. the mortgage balance now lives in calculator cell `B17`). **For every field, if the value is missing, blank, or non-numeric, the script falls back to the `Fact Finder` sheet of the client's workbook using the exact row indices in the fallback table below.**

| Row | FF field label | Calculator field | Notes |
|-----|---------------|-----------------|-------|
| 1 | Current age | Current age | Integer. If non-numeric → fallback |
| 2 | Planned retirement age | Planned retirement age | Integer |
| 3 | Annual gross income | Annual gross income | Numeric. If entered as composite free text (e.g. `"$85,000 (Base salary + $50,000 Commissions)"`), the script sums the dollar figures it finds (→ $135,000) and sets the `income_from_freetext` flag — **confirm the intended gross with the adviser**, since the base/commission split is ambiguous |
| 5 | Partner's gross income | Partner's gross income | Numeric; 0 if blank/NaN |
| 6 | Partner's after tax annual income | Partner's after tax annual income | **Spreadsheet quirk: when partner gross = $0 the calculator returns $700 (a phantom LITO artefact). Always zero this out if partner gross income is $0.** Rule: `p_at = 0 if p_gross == 0 else Insurance_Inputs_row_6_value` |
| 7 | Years of income to leave your family | Years of income to leave your family | Integer. This cell is `='Fact Finder'!B138`, which is `='Type Here'!C117`, so a **blank** client answer shows as **0** — that 0 is treated as unanswered (defaulted), not as an explicit 0, so the calculator's flat 5 years (D6) applies. A 0 only counts when the client actually typed 0 (the script follows the formula chain to the answer cell). Text with no digits or blank → defaulted (override cells B64/B65 left blank → flat 5) |
| 8 | Outstanding mortgage ($) | Outstanding mortgage ($) | Numeric → fallback |
| 9 | Other debts ($) | Other debts ($) | Numeric; 0 if blank → fallback |
| 10 | Superannuation available to dependants ($) | Superannuation available to dependants ($) | Numeric → fallback. The script also reads individual fund names from Fact Finder row 91 (0-indexed = Excel row 92) and resolves each to a `platform_fees.json` product key using `find_product_key()` from `calc_fees.py`. Results stored as `super_funds: [{name, balance, product_key}]` in the output JSON — used by newsoatool's fee-comparison auto-derive to avoid zeroing admin fees for known funds. `product_key` is `null` when no confident match is found (no guess). |
| 11 | Liquid savings ($) | Liquid savings ($) | **Often non-numeric ("Yes") in FF** → fallback always |
| 12–16 | Child 1–5 Age | Child 1–5 Age | **Leave blank (do not write anything) if the value is 0, NaN, or missing.** Only write the value if it is a positive integer. A 0 in the calculator is treated as a child aged 0 (infant) and will generate ~$315,000 in child-raising costs → fallback |
| 17 | Existing life cover (retained) ($) | Existing life cover (retained) ($) | **0 by default** — group cover is replaced, not retained. Only non-zero if FF Manual Entry row 27 explicitly says cover is retained → see fallback note below |
| 18 | Existing TPD — inside super (retained) ($) | Existing TPD — inside super (retained) ($) | **0 by default** — same rationale as life cover |
| 19 | Existing TPD — outside super (retained) ($) | Existing TPD — outside super (retained) ($) | Numeric; 0 if blank or non-numeric → fallback |
| 20 | Existing monthly IP benefit (retained) ($) | Existing monthly IP benefit (retained) ($) | Numeric; 0 if blank → fallback |
| 21 | Weeks of sick leave accrued | Weeks of sick leave accrued | The FF often stores this as a string like **"263 hours"** (with a text suffix). The script strips the units label, extracts the leading number, then applies the hours → weeks conversion if the raw value > 52 (÷ 38, standard 38-hr work week). Example: "263 hours" → 263 ÷ 38 = 6.9 weeks. |
| 22 | Existing Trauma cover | Existing Trauma cover | Numeric; 0 if "No" or blank → fallback |
| 23 | ~~Spare income per month~~ | — | **Do NOT read from Insurance Inputs row 23.** Current FF templates have "Monthly living expenses during recovery" at this row, which is not spare income. Always read spare income directly from **Fact Finder sheet B42** (0-indexed row 41). |

---

### Fallback: Fact Finder sheet field locations

When any Insurance Inputs value is missing, non-numeric, or flagged for fallback, read from the **`Fact Finder`** sheet (column 1, 0-indexed rows).

#### Column patterns — not all rows are the same

The Fact Finder sheet has three distinct column layouts. Use the correct one for each row:

**Pattern A — Single value (col 1 only):**
The value is always in col 1. Cols 2–9 are NaN or irrelevant context.
Applies to: DOB (row 14), retirement age (row 7), gross income (row 31), spouse income (row 48), liquid savings (row 70), mortgage debt (row 73), insurance outside super (rows 134–138), sick leave (row 138), years income (row 137), spare income (row 42).
```python
value = ff.iloc[row, 1]
```

**Pattern B — Multi-value, odd columns (fund / debt sections):**
Col 0 = label, col 1 = item 1 value, col 2 = repeating label, col 3 = item 2 value, col 4 = repeating label…
Values sit in ALL odd columns (1, 3, 5, …). **Scan dynamically up to the sheet width** — never hardcode a fixed column list, as the number of funds/debts may vary.
Applies to: Account Balance (row 93), Other debt value (row 80), Life insurance (row 101), TPD insurance (row 102), IP per month (row 103).
```python
value = sum(safe_num(ff.iloc[row, c]) for c in range(1, ff.shape[1], 2))
```

**Pattern C — Dependants (mixed labelling):**
Same underlying structure as Pattern B (values in odd columns, labels in even), but the repeating label text in even columns differs from the col 0 label. The type label is in col 0 for slot 1, then repeats in even cols 2, 4, 6… for subsequent slots. Values (type string or age integer) are in odd cols 1, 3, 5…
Applies to: Dependant type (row 54), Dependant age (row 55).
```python
# For each odd column, check the PRECEDING even column (col-1) or col 0 for the slot type
children = []
for c in range(1, ff.shape[1], 2):
    dep_type = str(ff.iloc[54, c])   # the value cell itself contains the type ("Child")
    age_val  = ff.iloc[55, c]
    if 'child' in dep_type.lower():
        try:
            v = int(float(age_val))
            if v > 0: children.append(v)
        except: pass
```

| Calculator field | FF row (0-indexed) | FF field label | Pattern | Fallback logic |
|---|---|---|---|---|
| Current age | Row 14 | "Date of Birth" | A | `today.year - dob.year - (1 if today < dob.replace(year=today.year) else 0)` |
| Planned retirement age | Row 7 | "What age do you want to access your super?" | A | Parse int; fallback 60 |
| Annual gross income | Row 31 | "Gross Income p.a [note: don't include investment income]" | A | Numeric |
| Partner's gross income | Row 48 | "Income of spouse (p.a.)" | A | 0 if blank |
| Partner's after tax income | Derived | — | — | **Always 0 if partner gross = 0.** Do not use any value from the calculator or Insurance Inputs for partner AT when gross is $0 — the spreadsheet returns $700 due to a LITO artefact |
| Years of income to leave family | Row 137 | "How many years would you like to cover your income for..." | A | Strip non-digits, parse int; default 1 |
| Outstanding mortgage ($) | Row 73 | "Debt Remaining" (row under "Primary Residence") | A | Numeric; 0 if blank |
| Other debts ($) | Rows 76 (0-idx) + 80 | "Debt Remaining" (row under "Investment Property") + "Other debt value" | A + **B** | **Sum of the investment property loan (`ff_pattern_a(ff, 76)`) and all personal-loan slots (`sum(safe_num(ff.iloc[80, c]) for c in range(1, ff.shape[1], 2))`).** The investment property loan (Excel row 77) was NOT read at all before 2026-09-01 — a real client's loan was silently invisible to the needs calculator. Also exposed on its own as `investment_property_debt` in the output JSON for audit. |
| Superannuation available to dependants ($) | Row 93 | "Account Balance" | **B** | **Dynamic sum of all odd columns:** `sum(safe_num(ff.iloc[93, c]) for c in range(1, ff.shape[1], 2))` — sums all fund balances. Individual fund names (row 91, 0-indexed = Excel row 92) and individual balances are also extracted as `super_funds` — see below. |
| Liquid savings ($) | Row 70 | "If yes - what is the approximate amount?" | A | Numeric; 0 if row 69 col 1 = "No" |
| Child ages | Row 55 | "What are the ages of your dependants?" | **C** | Dynamic scan of all odd columns — see Pattern C above |
| Existing life cover (retained) | Row 101 | "Life insurance" | B | **Use 0** — group cover being replaced |
| Existing TPD inside super (retained) | Row 102 | "TPD insurance" | B | **Use 0** — group cover being replaced |
| Existing TPD outside super (retained) | Row 134 | "Do you have any existing TPD insurance outside superannuation?" | A | 0 if "No"; ask adviser if "Yes" |
| Existing monthly IP benefit (retained) | Row 103 | "Income protection (per month)" | B | 0 if all zero; ask adviser if non-zero |
| Weeks of sick leave | Row 138 | "How many weeks of sick leave have you accrued?" | A | If value > 52, divide by 38 (hours → weeks) |
| Existing Trauma cover | Row 136 | "Do you have any existing trauma insurance outside superannuation?" | A | 0 if "No"; ask adviser if "Yes" |
| Spare income per month | Row 42 | "IF spare income - approx. how much per month?" | A | Numeric; 0 if blank |

**Important — other debts may be intentionally excluded:** The `Other debts ($)` field in the Insurance Inputs sheet includes all non-mortgage debts (personal loans, car loans, etc.). Advisers sometimes deliberately populate the calculator with $0 for this field, choosing to exclude minor debts from the insurance needs calculation even when they are present in the fact find. When `other_debts > 0`, flag the value to the adviser before populating and confirm whether to include it: *"Other debts of $X,XXX found in the Fact Finder — include in the insurance needs calculation?"* Default to including it unless the adviser says otherwise.

**Important — existing cover defaults to 0:** The existing Life and TPD group cover shown in the FF (rows 101–102) is the cover the client currently holds within their old super fund. In a typical Brightday engagement this cover is being *replaced* by the new recommended cover — it is **not** retained. Setting it to 0 in the calculator ensures the full recommended cover need is shown. If the advice is to retain some existing cover (e.g. a standalone policy outside super), the adviser must explicitly confirm the retained amount — do not pull the group cover figure automatically.

### Manual entry fields (rows 27–29 of Insurance Inputs sheet)

These are populated from the KYC File Note if available, otherwise from the FF:

| Row | Field | Source |
|-----|-------|--------|
| 27 | Life: "Existing life cover might be retained" | Text note — pass through as-is |
| 28 | TPD: IP Benefit period | Extract from KYC note (e.g. "To age 65", "5 years", "2 years"). **Must be confirmed before the TPD income component is zeroed — do not silently assume "To age 65" (see the guard below).** |
| 29 | IP: IP waiting period (months) | Derived from calculator's waiting period recommendation after Step 3 |

### KYC note extraction for IP benefit period

If a KYC File Note was found, run:

```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/extract_kyc_ip.py "<path_to_kyc.docx>"
```

This searches the KYC document text for the IP benefit period recommendation (e.g. "To age 65", "5 years") and prints it. Use this value in the calculator's TPD tab IP benefit period dropdown and manual entry row 28.

### Respecting adviser/KYC overrides (MANDATORY — read before Step 2)

**Why this exists.** The v3.1 calculator's Strategy A Life/TPD formula is
`Years to Retirement × Gross Income`, undiscounted. Left to its default, this
produces implausible multi-million-dollar figures for most clients — confirmed
across a 10-client sweep of the book (2026-09-14), where every client's estimate
came in 2–21× their prior recommended figure, and two clients who had **declined
insurance advice entirely** would still have received a computed dollar
recommendation. The formula default is not wrong for a client with no documented
guidance, but it must **never silently override what the client/adviser has
actually said.**

**While reading the KYC File Note and conversation notes in Step 1, also capture
any of the following** and add them to the `inputs` block of the ff_inputs JSON
before running Step 2 (all optional — omit a field entirely if nothing was
documented; never guess a value):

| ff_inputs field | What to look for in KYC/conversation notes | Example |
|---|---|---|
| `life_in_scope` | The client explicitly declined Life insurance, or has no dependants and doesn't want cover | Casey Carrow: "no dependants... declined Life" → `false` |
| `tpd_in_scope` | Client declined TPD, or insurance advice generally | Devon Dunmore: "insurance declined... TPD removed" → `false` |
| `ip_in_scope` | Client declined Income Protection | Devon Dunmore: "IP declined" → `false` |
| `years_income_to_leave_family` | An income-replacement period the **adviser or client explicitly stated** (different from the flat 5 years), or a debt-clearance-only ask with no income component. **Never infer it from circumstances:** "single / no dependants" is NOT a reason to set 0 — v3.6 applies the flat 5 years (Tom, 2026-09-18), and for a single client with no dependants the script already puts it in TPD only (see Step 2 item 4). Only an explicit adviser/client instruction (quoted in the reason) sets a different figure (2026-10-19, Ethan Shaw) | Finley Fenwick: wants Life "to clear the mortgage... left over for the children" — a debt-and-lump-sum need, not income replacement → `0`. **A value of 0 is meaningful and must be written, not treated as absent.** |
| `tpd_income_replacement_years` | Same concept as above, but for TPD specifically (TPD has no existing field to reuse — this is a new one) | |
| `life_target_note` | A client-stated dollar figure or cover level for Life | Blake Brookfield: "keep the same level of Life coverage" ($301,000) → the quoted note, verbatim |
| `tpd_target_note` | Same for TPD | Emery Radley: wants cover "matched" to an existing $500,000 policy |

**These are never silently substituted for the calculator's own formula.** A
documented target note surfaces as a `V11_DOCUMENTED_TARGET` CONFIRM flag at the
Step 5.5 gate — the adviser decides whether to present the calculator's Strategy A
figure, the documented client figure, or Strategy B. An in-scope decline (`false`)
*is* mechanically enforced (Strategy A renders "Out of scope", not a dollar
figure) because there is no judgement call left once the client has said no. A
general affordability comment with no specific figure or period ("keep it
affordable", "best value for money") cannot be mechanically captured — note it for
the adviser in your Step 6 summary instead.

---

## Step 2 — Populate the calculator

```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/populate_inscalc.py \
  --template "<path_to_blank_template.xlsx>" \
  --inputs "/tmp/inscalc_temp/[client]_ff_inputs.json" \
  --output "/tmp/inscalc_temp/Insurance Needs Calculator - [Client Full Name].xlsx"
```

**Build in scratch, not OneDrive.** The `--output` above is a **local scratch path**
(`/tmp/inscalc_temp/`), not the client's OneDrive folder. The calculator is populated and
recalculated locally, then landed into OneDrive exactly once at the end of Step 3 — so
OneDrive never sees the multi-write populate+recalc churn or a half-written file.

This script:
1. Copies the blank v3.1 template to the output path
2. Opens it with openpyxl (preserve formulas — **do not open with `data_only=True`**)
3. Writes each input value into the **`Fact Finder`** sheet at its mapped cell (see
   `populate_inscalc.py`'s `FF_CELLS` for the exact row/column map — source of truth
   is the script, not this table). **For child age cells (B50:B52 — the v3.1 template
   has 3 slots, not 5): only write a value if the child age is a positive integer. If
   there is no child for that slot, do not write anything — leave the cell blank.**
   Writing 0 to a child slot causes the calculator to treat it as an infant and adds
   ~$315,000 in child-raising costs per slot.
4. **Income replacement (v3.6): does NOT write any years figure by default.** v3.6
   replaced the old Years-to-Retirement basis with a flat per-client default of 5
   years living in the template's `D6` cell. The script writes the Life/TPD override
   cells (`B64`/`B65`) **only** when the adviser/KYC explicitly documented an
   income-replacement period (i.e. `years_income_to_leave_family` was not defaulted,
   or was set via `overrides.json`); otherwise it leaves them blank so `D6`'s flat 5
   applies. It no longer derives or writes anything to `C6` (now the "Income
   Replacement" label cell).
   **Single with no dependants (2026-10-19):** when the Fact Finder clearly shows
   no partner (Marital Status single/divorced/separated/widowed), "No" to other
   dependants and no child ages, and no explicit years were given, the flat 5 years
   applies to **TPD only**: the script writes `B64 = 0` (Life) and leaves `B65`
   blank (TPD keeps 5). Flags: `single_no_dependants`,
   `life_income_replacement_zeroed_single_no_dependants`. Anything unclear → both keep 5.
   **Linked TPD cannot exceed Life:** `extract_results.py` lifts the recommended Life
   (Strategy A and B) to the TPD figure whenever TPD is higher, recording
   `strategy_a.life_assessed_need` and `strategy_a.life_linked_uplift_to_tpd`
   (Strategy B: `life.assessed_need` / `life.linked_uplift_to_tpd`). The SOA shows
   the uplift line and keeps the linked-structure paragraph; V9 accepts the uplift.
5. Converts `weeks_sick_leave` to days (×5) for B7 — the v3.1 sheet expects days, the
   JSON stores weeks (shared convention with the rest of the pipeline). It also replaces
   `'Income Protection'!B12` ("Effective Waiting Period" — the template's
   `MAX(B7,30)` showed 40 sick days as a "40 days" wait, ignoring weekends) with the
   **nearest standard waiting period** to the sick leave in calendar days
   (days ÷ 5 × 7; tie → shorter wait; 30-day floor), and writes the working in D12
   ("40 sick days = 8 weeks = 56 calendar days → nearest standard waiting period").
6. Sets the IP benefit period cell (B46 — expects **2, 5, or 65**, not free text).
   **Do not silently accept a "To age 65" fallback if `ip_benefit_period` is
   `"NOT CONFIRMED"` — leave B46 blank so the calculator's own default applies, and
   let the Step 5.5 `V7_IP_PERIOD_UNCONFIRMED` gate catch it.**
7. Writes the **cover-scope toggles** (B61–B63) and **income-replacement-period
   overrides** (B64–B65) captured in the previous section — left blank (calculator
   default applies) unless the corresponding ff_inputs field was set.
8. Writes the **documented-target reference notes** (B66–B67) — reference only, never
   used in a formula.
9. Saves the file

**Partner AT income quirk:** unchanged from the old pipeline — if partner gross
income is $0, ignore any partner after-tax figure (LITO artefact); `extract_ff_inputs.py`
already applies `p_at = 0 if p_gross == 0`.

---

## Step 3 — Recalculate the calculator

openpyxl writes formulas as strings but does not evaluate them, so the cached
values are stale after Step 2. Use LibreOffice to recalculate.

**Important — force recalculation on load.** LibreOffice defaults to *"prompt"*
for recalculating Excel files, which is a no-op in headless mode — the file
converts but the formulas are NOT recomputed, and `extract_results.py` then reads
stale/blank values. Point LibreOffice at a throwaway user profile that sets
recalc-on-load to *always* (`OOXMLRecalcMode` / `ODFRecalcMode` = 0):

```bash
# Work entirely in a local scratch dir — NEVER recalculate the deliverable in place
# inside OneDrive (an ~11s full rewrite of a syncing file → upload churn, version-history
# spam, a conflict window, and a CORRUPT calculator if soffice is interrupted mid-write).
work="/tmp/inscalc_temp"; mkdir -p "$work/out" && chmod 700 "$work"

# Per-RUN LibreOffice profile (not a shared ~/.inscalc_lo_profile) so concurrent runs
# don't fight over one profile, set to always recalculate on load.
profile="$work/lo_profile"
mkdir -p "$profile/user"
cat > "$profile/user/registrymodifications.xcu" <<'XCU'
<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
XCU

# Recalculate the SCRATCH copy into $work/out (macOS soffice path shown; on Windows use
# "/c/Program Files/LibreOffice/program/soffice.exe", else `which soffice`). Capture the
# PID and wait on it — NEVER `pkill -f soffice`: that also kills another skill's in-flight
# conversion (the pipeline chains kycnote→inscalc→soatool) and the human's LibreOffice.
calc_file="$work/Insurance Needs Calculator - [Client Full Name].xlsx"
/Applications/LibreOffice.app/Contents/MacOS/soffice \
  --headless --calc \
  --convert-to xlsx:"Calc MS Excel 2007 XML" \
  "$calc_file" \
  --outdir "$work/out" \
  -env:UserInstallation=file://"$profile" &
soffice_pid=$!
wait "$soffice_pid" || { echo "ERROR: soffice recalculation failed (exit $?)" >&2; exit 1; }
recalc="$work/out/Insurance Needs Calculator - [Client Full Name].xlsx"

# Land the finished calculator into the client's OneDrive folder in ONE atomic step —
# copy to a sibling .part, then rename (same-filesystem rename is atomic). OneDrive only
# ever sees a complete file.
dest="<output_path>/Insurance Needs Calculator - [Client Full Name].xlsx"
cp "$recalc" "$dest.part" && mv -f "$dest.part" "$dest"
echo "Calculator landed at: $dest"
```

Locate LibreOffice with `which libreoffice` / `which soffice`, or on Windows at
`C:\Program Files\LibreOffice\program\soffice.exe`.

**If LibreOffice cannot recalculate the file, `extract_results.py` now HARD STOPS**
(exit 2) rather than silently substituting the Appendix A direct method — because
Appendix A **omits the Medicare levy** and yields different cover figures (~2% of
income), which would silently change the advice. The check is a pair of sentinel cells,
`Life Insurance!B4` (Strategy A income replacement) and `Income Protection!B5` (gross
monthly income) — at least one is always > 0 for any real working client — the error
message names these cells and confirms neither produced a cached value. When this happens:

1. Report the stop to the paraplanner in Teams with the script's message.
2. Preferred fix: get LibreOffice working (install / correct path) and re-run Step 3
   so the calculator is genuinely recalculated.
3. Only if Appendix A is genuinely acceptable for this client **and the paraplanner
   explicitly approves it**, re-run with the opt-in flag:

   ```bash
   python3 ~/.openclaw/workspace/skills/inscalc/scripts/extract_results.py \
     "/tmp/inscalc_temp/out/Insurance Needs Calculator - [Client Full Name].xlsx" \
     "/tmp/inscalc_temp/[client]_inscalc_results.json" --allow-appendix-a
   ```

   Never pass `--allow-appendix-a` without that explicit approval.

After recalculation, verify the output file exists and that `extract_results.py`
reports `calculation_method: calamine_cached_values` (not `appendix_a_direct`).

---

## Step 4 — Extract results

```bash
# Extract from the SCRATCH recalculated file ($recalc from Step 3), not the OneDrive copy.
python3 ~/.openclaw/workspace/skills/inscalc/scripts/extract_results.py \
  "/tmp/inscalc_temp/out/Insurance Needs Calculator - [Client Full Name].xlsx" \
  "/tmp/inscalc_temp/[client]_inscalc_results.json"
```

This script reads the recalculated file using `python-calamine` (reads cached formula values) and extracts the cover figures from all four tabs.

> **Cell map — source of truth is the script.** The v3.1 template places
> **Strategy A in column B (0-indexed col 1)** and **Strategy B in column C (col 2)**
> on every cover sheet, one figure each. `extract_results.py` encodes this exact map
> and also **derives the `strategy_a` and `strategy_b` output blocks itself** — no
> manual post-step. If the template layout changes, update `extract_results.py` (and
> re-verify against a known client) rather than editing prose here. Optional 3rd arg:
> pass the `ff_inputs.json` path explicitly if the automatic lookup can't find it (used
> only by the Appendix A fallback).

You can pass the inputs JSON as an optional third argument:

```bash
python3 .../extract_results.py "<recalculated.xlsx>" "<out.json>" "<ff_inputs.json>"
```

> **Sheet name note:** the script matches any sheet whose name *contains* "Life Insurance", "TPD Insurance", "Income Protection", or "Trauma Insurance" (tolerating emoji-prefixed names from older templates).

**Cover-sheet layout, current since the 2026-09-17 Fact-Finder restructure (Strategy
A = col B, Strategy B = col C, Strategy C = col D on Life/TPD only; rows 0-indexed).
The mortgage moved out of Fact Finder's Debts section (B25, now an unused "Keep
Empty" placeholder) into the Expenses section (B17) — every debt-total formula
below that used to rely on the Fact Finder "Total Debts" cell (B30) now has to add
B17 back explicitly, since B30 alone no longer includes it:**

| Sheet | Strategy A | Strategy B | Strategy C |
|---|---|---|---|
| Life Insurance | row 12 = sum insured, `SUM` of rows 2–9 (**no scope guard on the raw SUM** — restored to `IF(scope="NO","OUT OF SCOPE",SUM(...))` on 2026-09-17 after Tom's edit briefly dropped it); rows 2–6 = D (debts excl. mortgage, `='Fact Finder'!B30-'Fact Finder'!B25`) / I (income repl., **flat `years × gross`, no PV/years-to-retirement** — Tom's change, default 5 years from Fact Finder D6) / M (mortgage, `='Fact Finder'!B17`) / E (education) / **Funeral/End-of-Life ($25k flat, NEW row)**; row 7 = $50k buffer (Strategy B/C only); row 8 = **Less: Total Assets (incl. Super)** — `=-'Fact Finder'!B37` where `B37` = ALL assets (Cash + Super + Investments + Other), now applied to **both** A and B. ⚠ This is broader than earlier drafts (which netted only Cash+Super) and reverses v3.4's "don't net super" rule — it materially reduces recommended Life cover; **confirmed intended by Tom (2026-09-18)** | row 12 = sum insured, plain `SUM` of the same rows — **no debt-clearing floor**, intentionally removed 2026-09-17 (was `MAX(debts+mortgage, debts+mortgage+50k−cash/super−existing)`); `validate_inscalc.py` V10 CONFIRMs (not FAILs) any client where this leaves a debt shortfall, for adviser disclosure. Strategy B's D row (row 2, `='Fact Finder'!B30`) **double-counted the mortgage** if the old, now-unused "Keep Empty" Debts-section field (B25) ever got a value — Strategy A's equivalent row already defensively subtracted B25, Strategy B's didn't. **Fixed 2026-09-17**: Strategy B row 2 is now `='Fact Finder'!B30-'Fact Finder'!B25`, matching Strategy A. Verified: filling B25 with a test value no longer changes Strategy B's total (was previously adding straight through to the sum insured on top of the mortgage already added via row 4). | row 12 = `MAX(TotalDebts+Mortgage, TotalDebts+Mortgage+50k−existing cover)` — no asset deduction at all; **fixed 2026-09-17** to add `+Mortgage` (was flooring on Fact Finder Total Debts alone, which no longer includes the mortgage, understating the floor by the full mortgage balance for any client with one); row 16 col B = `"YES — consider presenting Strategy C instead of B"` / `"No"` trigger text (A ≤ B) |
| TPD Insurance | row 11 = sum insured, `SUM` of rows 2–8 (scope guard restored, same as Life); row 2 = Total Debts, now `='Fact Finder'!B30 + 'Fact Finder'!B17` (debts + mortgage combined in one row, unlike Life's split D/M); rows 4–5 = care/rehab ($50k) / home mods ($30k, not $40k); row 7 = **Less: Cash/Offset Account (excl. Super)** — same cash+investments+other formula as before, just relabeled, now applied to **both** A and B | row 11 = sum insured, plain `SUM` — same no-floor caveat and V10 gate as Life | row 11 = same `MAX(TotalDebts+Mortgage, ...)` fix as Life; row 15 col B = same trigger text |
| Income Protection | row 4 = gross monthly; row 5 = 70% benefit; row 11 = waiting period (text); row 14 = benefit period (text); row 17 = monthly benefit, **or `"OUT OF SCOPE"`** | row 17 = monthly benefit; waiting "90 days"; period "2 years" | — (Strategy C does not apply to IP) |
| Trauma | rows 4–8 = recovery-cost line items; row 11 = sum insured (TEXT: `"DEFERRED"` or `"$X"`) | Deferred | — (Strategy C does not apply to Trauma) |

**Life row indices shifted by +1 from pre-2026-09-17 documentation** (the new Funeral
row is inserted at row 6, pushing buffer/assets/existing-cover/sum-insured down one
row each) — see `extract_results.py`'s `extract_from_file()` for the exact 0-indexed
row map (`life_rows` uses rows 2,3,4,5,6,8,9,12; `tpd_rows` is unchanged at
2,3,4,5,6,7,8,11). TPD did **not** shift — no row was inserted there.

The IP marginal tax rate and after-tax benefit are **not** on the sheet —
`extract_results.py` recomputes them from gross income (ATO 2025-26). Trauma row 11
is a TEXT cell: the script detects `"DEFERRED"` and sets the Strategy A cover to $0
with a `deferred: true` flag; Life/TPD/IP row 12/11/17 similarly detect
`"OUT OF SCOPE"` text and set the recommended figure to $0 with an
`in_scope: false` flag — see "Respecting adviser/KYC overrides" in Step 1.
`extract_results.py` also independently recomputes the Strategy C trigger (Strategy
A ≤ Strategy B) in Python rather than only trusting the sheet's trigger-row text, so
it's correct even via the Appendix A fallback, which has no equivalent cell.

**DECIDED 2026-09-17 (Tom) — Strategy A/B debt-clearing floor intentionally
removed.** The live calculator's Strategy A and Strategy B Sum Insured formulas
were changed from a `MAX(0, ...)` / `MAX(debts, ...)` wrapper to a plain `SUM()` of
the visible rows. This means: (1) Strategy A can now go negative for an
asset/cover-rich client (no floor at $0); (2) Strategy B can now recommend **less
than the client's total debts** for an asset-rich client. Confirmed on a real
client file (Joshua Franklin): Strategy B Life came out at $132,066 against
$373,000 of total debts. **This is a deliberate, confirmed decision, not a
defect** — Tom didn't want all assets deducted as though guaranteed sellable, and
was willing to accept Strategy B no longer guaranteeing debt clearance as the
trade-off. Do not restore the floor formula. The "Strategy B never falls below
total client debts" claim has been removed from Appendix 8 and the calculator's
Summary tab (previously a hard rule stated in both places) — see the Appendix 8 PR
and the Summary tab edit, both 2026-09-17. `validate_inscalc.py`'s
**V10_STRATEGY_B_BELOW_DEBTS** / **V10_STRATEGY_B_NEGATIVE** /
**V15_STRATEGY_A_NEGATIVE** checks are CONFIRM (not FAIL): the adviser still needs
to know a debt shortfall exists so it can be disclosed, but the figure itself is
not an error.

**Known limitations (documented on the calculator's Instructions sheet and directly on the Fact Finder section headers as of 2026-09-16 — flagged by a paraplanner question, deliberately left as-is rather than changed):**

- **Annual Household Expenses is informational only — except Mortgage/Rent, which is NOT.** As of 2026-09-17, the Fact Finder's "Mortgage / Rent (p.a.)" cell (B17) **is** used — by Life's M row and TPD's Total Debts row — despite the section header above it still reading "(informational only — not used in any calculation)". That header is now stale/misleading for this one field; the other expense lines (Living Expenses, Private School Fees, Child Care/Activities, Other Regular Expenses) remain genuinely unused by any cover calculation.
- **Existing assets are assumed fully realisable at face value.** There is no haircut for CGT on liquidating investments, for superannuation's TPD "permanent incapacity" condition-of-release delay, or for general liquidity timing. This is a deliberate simplification, not an oversight — raise it with the team if a client's circumstances make the face-value assumption materially wrong (e.g. a TPD claim relying heavily on an illiquid or hard-to-access super balance).
- **The asset offset now differs by cover, and by sub-total vs sub-investment.** Life nets off Cash/Offset **+ Super**; TPD nets off Cash/Offset + Investments + Other, **excluding** Super. `extract_ff_inputs.py`'s input schema only exposes a single combined `liquid_savings` bucket (cash + investments + other) rather than cash alone, so the Appendix A fallback (`direct_calculate()` in `extract_results.py`) approximates Life's offset as `liquid_savings + super_available_to_dependants`, which can double-count investments/other assets that the live sheet would exclude from Life. This only affects the `--allow-appendix-a` fallback path, not the primary LibreOffice-recalc extraction.

**Fact Finder sheet — cover-scope and override cells (added 2026-09-14, appended after
row 58 so no existing formula reference shifts):**

| Cell | Meaning | Default if blank |
|---|---|---|
| B61 | Life in scope? (YES/NO) | YES — Life computes normally |
| B62 | TPD in scope? (YES/NO) | YES |
| B63 | IP in scope? (YES/NO) | YES |
| B64 | Life income-replacement period override (years) | blank = use the flat income-replacement default in D6 (5 years, v3.6) |
| B65 | TPD income-replacement period override (years) | blank = use the flat income-replacement default in D6 (5 years, v3.6) |
| B66 | Client-documented target Life figure (reference text, not used in the formula) | blank |
| B67 | Client-documented target TPD figure (reference text, not used in the formula) | blank |

---

## Step 5 — Build the results JSON

Write the final results JSON to:
`/tmp/inscalc_temp/[client]_inscalc_results.json`

**And** copy it to the client's Brightly folder:
`[ClientFolder]/Brightly/[Client Full Name]_inscalc.json`

### Results JSON format

```json
{
  "meta": {
    "client_full_name": "Liam Grant Sawyer",
    "date": "04/06/2026",
    "ff_path": "/path/to/FactFinder.xlsx",
    "kyc_path": "/path/to/KYC FileNote.docx",
    "calculator_path": "/path/to/Insurance Needs Calculator - Liam Grant Sawyer.xlsx"
  },
  "inputs": {
    "current_age": 32,
    "retirement_age": 60,
    "annual_gross_income": 130000,
    "partner_gross_income": 30000,
    "years_income_to_leave_family": 1,
    "outstanding_mortgage": 350000,
    "other_debts": 0,
    "super_available_to_dependants": 150283.95,
    "super_funds": [
      {"name": "REST", "balance": 150283.95, "product_key": "rest_super_accum"}
    ],
    "liquid_savings": 30000,
    "children_ages": [5, 8],
    "existing_life_cover": 0,
    "existing_tpd_inside_super": 0,
    "existing_tpd_outside_super": 0,
    "existing_ip_monthly": 0,
    "weeks_sick_leave": 7.9,
    "existing_trauma_cover": 0,
    "ip_benefit_period": "To age 65"
  },
  "life": {
    "strategy_a_dime": {
      "d_debts": 0,
      "i_income": 94769,
      "m_mortgage": 350000,
      "e_expenses": 339000,
      "child_raising_total": 339000,
      "funeral_expenses": 25000,
      "subtotal": 808769,
      "less_existing": 180284,
      "cover_required": 628485,
      "in_scope": true,
      "income_replacement_years_override": null,
      "documented_target_note": null
    },
    "strategy_c_self_insurance": {
      "cover_required": 400000,
      "triggered": false,
      "basis": "Total debts + $50,000 buffer, ignoring super and other assets entirely (existing cover still deducted)."
    }
  },
  "tpd": {
    "ip_benefit_period": "To age 65",
    "strategy_a_needs": {
      "total_debts": 350000,
      "income_replacement": 3120000,
      "care_rehab": 50000,
      "home_modifications": 30000,
      "less_existing": 30000,
      "cover_required": 540000,
      "in_scope": true,
      "income_replacement_years_override": null,
      "documented_target_note": null
    }
  },
  "ip": {
    "annual_gross_income": 130000,
    "monthly_gross_benefit_70pct": 7583,
    "recommended_monthly_benefit_gross": 7583,
    "marginal_tax_rate": 0.30,
    "after_tax_monthly_benefit": 5308,
    "suggested_waiting_period": "60 days",
    "waiting_period_basis": "40 sick days = 8 weeks = 56 calendar days → nearest standard waiting period: 60 days",
    "recommended_benefit_period": "To age 65"
  },
  "trauma": {
    "strategy_a_recovery": {
      "medical_costs": 80000,
      "income_gap_ip_wait": 0,
      "living_expenses_recovery": 48806,
      "less_partner_income_recovery": 1250,
      "modifications_debt_buffer": 140000,
      "subtotal": 267556,
      "less_savings_existing": 30000,
      "cover_required": 237556
    }
  },
  "strategy_a": {
    "life_in_scope": true,
    "life_recommended": 628485,
    "tpd_in_scope": true,
    "tpd_recommended": 540000,
    "ip_in_scope": true,
    "ip_monthly_gross": 7583,
    "ip_waiting_period": "60 days",
    "ip_benefit_period": "To age 65",
    "trauma_recommended": 237556
  },
  "strategy_b": {
    "basis": "Price-Sensitive Alternative — debt-plus-buffer lean default. Not the recommended strategy. Always shown alongside Strategy A so the adviser and client can compare full cover against the affordable alternative and understand exactly what is given up.",
    "total_debts": 350000,
    "life": {
      "sum_insured": 400000,
      "structure": "Standalone",
      "basis": "Total debts + $50,000 end-of-life buffer, less existing assets (incl. super) and existing cover, floored at total debts",
      "debt_clearing_floor": 350000,
      "gap_vs_strategy_a": 228485,
      "gap_pct_of_need": 36.4,
      "status": "Partial"
    },
    "tpd": {
      "sum_insured": 400000,
      "structure": "Linked to Life (TPD claim reduces Life sum insured)",
      "basis": "Total debts ($350,000) + $50,000 change-of-life buffer",
      "gap_vs_strategy_a": 140000,
      "gap_pct_of_need": 25.9,
      "status": "Partial"
    },
    "ip": {
      "monthly_benefit_gross": 7583,
      "waiting_period": "90 days",
      "benefit_period": "2 years",
      "gap_vs_strategy_a": 0,
      "gap_pct_of_need": 0,
      "status": "Covered — same benefit amount, reduced structural protection (see disclosures)",
      "self_insurance_disclosures": {
        "waiting_period": "No benefit is paid for the first 90 days of a claim. The client must self-fund this period from sick leave, annual leave and savings — approximately three months of living expenses. If the client could not sustain 90 days without income, a shorter waiting period should be considered.",
        "benefit_period": "Payments stop after 2 years even if the client is still unable to work. This is a deliberate affordability trade-off — it reduces the premium materially but does not provide income replacement beyond 2 years in the event of a long-term or permanent disability."
      }
    },
    "trauma": {
      "sum_insured": 0,
      "status": "Deferred",
      "gap_vs_strategy_a": 237556,
      "gap_pct_of_need": 100
    },
    "shortfall_table": [
      { "cover": "Life",   "strategy_a_need": 628485, "strategy_b_amount": 400000, "gap": 228485, "gap_pct": 36.4, "status": "Partial" },
      { "cover": "TPD",    "strategy_a_need": 540000, "strategy_b_amount": 400000, "gap": 140000, "gap_pct": 25.9, "status": "Partial — linked structure" },
      { "cover": "IP",     "strategy_a_need": 7583,   "strategy_b_amount": 7583,   "gap": 0,      "gap_pct": 0,    "status": "Covered — 90-day wait / 2-year benefit (see disclosures)" },
      { "cover": "Trauma", "strategy_a_need": 237556, "strategy_b_amount": 0,      "gap": 237556, "gap_pct": 100,  "status": "Deferred" }
    ],
    "prioritisation_statement": "Strategy B prioritises Life and TPD to the debt-clearing floor plus a $50,000 buffer as the highest-priority need (protecting the family from immediate debt obligations). Income protection is retained at the full benefit amount — the premium reduction comes from structural changes only (90-day waiting period and 2-year benefit period), not from reducing the monthly benefit. Trauma is deferred as the most discretionary of the four covers. If further reduction were needed, the next step would be to reduce the IP sum insured to the extent the waiting-period buffer can be self-funded, followed by Life and TPD sum insured — but Life would never be reduced below the debt-clearing floor.",
    "compliance_notes": {
      "recommendation": "Strategy A (Comprehensive) is the recommended strategy. Strategy B is an alternative for clients who state premium cost is a binding constraint — it is not a recommendation in its own right without the adviser capturing the client's affordability objective in the scope of advice.",
      "gap_disclosure_required": "All shortfalls versus the Strategy A need floor must be disclosed to the client and the client's acknowledgement captured on file before Strategy B is recommended.",
      "premium_estimates": "ILLUSTRATIVE ONLY — not a rating engine. Real insurer quotes required before client presentation.",
      "best_interests_evidence": "Strategy A must always be presented alongside Strategy B. Showing both strategies is the best-interests evidence that the comprehensive option was considered."
    }
  }
}
```

### Strategy A and Strategy B — produced automatically by Step 4

`extract_results.py` reads Strategy A (calculator column B) and Strategy B (column C)
directly and builds the `strategy_a` and `strategy_b` output blocks itself — **no manual
derivation step is needed.** The calculator is the single source of truth for both
strategies (including the Strategy B debt-clearing floor and the shortfall/gap
percentages); the agent does not recompute them.

If — and only if — the Appendix A fallback path is used (no LibreOffice, explicit
`--allow-appendix-a` approval), the script computes Strategy B itself as
`max(total_debts, total_debts + 50,000 − existing_cover)` for Life/TPD, deferred Trauma,
and the same IP benefit with a 90-day wait / 2-year period — replicating what the
calculator's column C would otherwise compute.

---

## Step 5.5 — Needs-analysis integrity gate (MANDATORY — do not skip)

The needs analysis drives the sums insured, the premium and the commission, so a silent
input or method error becomes a client-facing over- or under-insurance error. **Every run
must pass through the integrity gate before the results JSON is handed to soatool.** Run:

```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/validate_inscalc.py \
    "/tmp/inscalc_temp/[client]_inscalc_results.json" \
    --ff-inputs "/tmp/inscalc_temp/[client]_ff_inputs.json" \
    --write \
    --client-folder "<client_folder_root>" \
    --trigger "run inscalc on [client]"
```

`--write` merges a `validation` block (`{status, flags[]}`) into the results JSON so soatool
and the qacheck can see it. Each flag has a `severity`, `code`, `title`, `detail` and
`adviser_action`. `--client-folder` (optional but recommended) appends the gate result to the
client's shared changelog so the soa-compliance-check can surface any open flags as prior
context — it is best-effort and never blocks the gate on failure.

**Act on the result by severity:**

- **`FAIL` (exit code 2) — STOP.** The figures are unreliable. Fix the cause (below),
  recalculate the calculator, re-run inscalc, and re-run the gate. **Never** hand a
  `FAIL` results JSON to soatool or present the figures.
- **`CONFIRM` — surface to the adviser and record the decision.** These are best-interests
  judgement calls the tool must not silently make. Present each to the adviser, get a
  decision, and note it in the results (and later in the SOA's needs-analysis rationale).
- **`WARN` — check and tidy.** Usually an arithmetic mismatch worth a look.

**What the gate checks (and the underlying rule):**

| Code | Severity | Rule |
|---|---|---|
| `V1_EXCEL_ERROR` | FAIL | Any Excel error (`#VALUE!`, `#REF!`, `#DIV/0!`, `#N/A`, …) anywhere in the inputs or results. A single error cell corrupts everything downstream. |
| `V2_NON_NUMERIC` | FAIL | A required numeric input (age, income, mortgage, debts) came through non-numeric after fallback. |
| `V3_CHILD_AGE_ZERO` | FAIL | A child age of **0** was written to the calculator — read as an infant, injecting ~$315k of child-raising cost. Empty child slots must be blank, never 0. |
| `V3_CHILD_COST_NO_CHILD` | CONFIRM | Child-raising cost in the Life need but no dependent child on file. |
| `V5_YEARS_IMPLAUSIBLE` | FAIL | "Years of income to leave your family" > 40, or equal to the client's age / retirement age — almost always an age typed in where a count of years belongs. |
| `V5_ZERO_WITH_DEPENDANTS` | CONFIRM | Income replacement **zeroed** (`years = 0`) for a client **with** dependants — the sole-provider trap (under-insurance). |
| `V5_POSITIVE_NO_DEPENDANTS` | CONFIRM | Income replacement (`years > 0`) for a client with **no** financial dependants — over-insurance. |
| `V6_LIFE_OVER_INSURANCE` / `V6_..._CONFIRM_DEPENDANT` | CONFIRM | Income-replacement Life recommended without a confirmed financial dependant. **Income-replacement Life needs a dependant who relies on the client's income**; otherwise point the adviser at the Strategy B (debt + $50k) figure. This is the headline over-insurance driver. |
| `V7_IP_PERIOD_UNCONFIRMED` | CONFIRM | IP benefit period not confirmed — the Strategy A IP structure cannot be finalised (see the A4 guard in Step 2). Note: under v3.1 the TPD income-replacement component is **not** zeroed when IP runs to age 65 — that "must tie to IP period" check no longer applies to this template. |
| `V8_*` | WARN | Life Strategy A (DIME) arithmetic that does not tie (D+I+M+E ≠ subtotal, subtotal − existing ≠ cover required) — a symptom of a corrupted cell, a double-counted line, or a manual override. |
| `V9_LIFE_REC_MISMATCH` | WARN | `strategy_a.life_recommended` doesn't match `life.strategy_a_dime.cover_required` — usually a stale/edited results JSON. |
| `V10_DEBT_FLOOR_BREACHED` | FAIL | Strategy B Life sum insured is below total debts — the debt-clearing floor is a hard red line and must never be breached. Skipped when Life is out of scope (a declined cover legitimately shows $0, not a breach). |
| `V11_DOCUMENTED_TARGET` | CONFIRM | A client-documented target figure was found for Life or TPD (`life_target_note`/`tpd_target_note`) and Strategy A's recommended figure doesn't match it. Never auto-resolved — the adviser decides which figure (Strategy A's formula, the documented client figure, or Strategy B) to present. |
| `V12_SCOPE_INCONSISTENT` | FAIL | A cover marked out of scope (`life_in_scope`/`tpd_in_scope`/`ip_in_scope` = false) still carries a nonzero recommended figure — the scope toggle didn't reach the calculator formula. Check the Fact Finder scope cell (B61/B62/B63) and re-run. |
| `V14_SELF_INSURANCE_SCENARIO` | CONFIRM | Strategy A has fallen to or below Strategy B (`strategy_c_self_insurance.triggered` = true) — an asset-rich, low-debt client where Strategy B's own asset offset has eroded its $50k buffer down to bare debts. Present Strategy C (`strategy_c_self_insurance.cover_required` — debts + $50k, no asset deduction at all) instead of the diminished Strategy B, framed as a self-insurance alternative. |

**Dependant status is the crux of the Life gate.** "Financial dependant" = a partner who is
not self-supporting (partner gross income below ~$30k) and/or a dependent child (age ≤ 22).
A **partner gross of $0 is ambiguous** (no partner vs a non-working dependent partner), so
the gate forces a confirm rather than guessing. Never recommend income-replacement Life
without a dependant on the file or a documented adviser justification.

**TPD composition (interpretation rule the gate can't fully see).** TPD Strategy A (Needs Checklist) is
`Total debts + Income × a flat number of years (default 5, adviser-overridable via Fact Finder
B65) + Care/rehab ($50k) + Home modifications ($30k) − Less: Cash/Offset excl. Super − existing
cover` — **no $50k buffer** (that only applies to Strategy B/C, not A). The income-replacement
component is **not** zeroed when IP runs to age 65 — the calculator carries it regardless of the
IP structure. It has **no funeral or child-raising component** — those belong to Life. If the
calculator's TPD line items show funeral/child labels, a $50k buffer, or debts appear in two
lines, correct the calculator; do not carry the mislabelled composition into the SOA.

Record the gate outcome for the adviser, e.g.: *"inscalc integrity gate: CONFIRM — income-replacement Life flagged; adviser confirmed [dependant / switched to debt+funeral figure]."*

---

## Step 6 — Display results and confirm

Show the user a clean side-by-side comparison of Strategy A (Top Cover — recommended) and Strategy B (Price-Sensitive Alternative — always shown, not recommended):

```
Insurance Needs Analysis — [Client Full Name]
════════════════════════════════════════════════════════════════════
                        Strategy A              Strategy B
                        Top Cover               Price-Sensitive Alt.
                        (RECOMMENDED)           (alternative only)
────────────────────────────────────────────────────────────────────
Life Insurance
  → Recommended:        $628,485                $400,000 (linked TPD)
    (DIME method)                                debts + $50k buffer, less assets
                                                 Gap: $228,485 (36%)

TPD Insurance           (IP benefit: To age 65)
  → Recommended:        $540,000                $400,000 (linked Life)
    (Needs Checklist)                            debts + $50k buffer, less assets
                                                 Gap: $140,000 (26%)

Income Protection
  Monthly benefit:      $7,583 / mo             $7,583 / mo *
  After-tax benefit:    $5,308 / mo
  Waiting period:       60 days                 90 days *
    (40 sick days = 8 weeks = 56 calendar days → nearest standard option)
  Benefit period:       To age 65               2 years *

  * Strategy B IP disclosures required:
    90-day wait: client self-funds first 90 days from leave/savings
    2-year benefit: payments stop after 2 years regardless of recovery

Trauma Insurance
  → Recommended:        $237,556                DEFERRED
    (Recovery Cost)                              Gap: $237,556 (100%)
────────────────────────────────────────────────────────────────────
⚠  Strategy B premiums: ILLUSTRATIVE ONLY — real quotes required
⚠  Strategy B is not a recommendation. If the client chooses it,
   capture the affordability objective in scope and disclose all gaps.
────────────────────────────────────────────────────────────────────
Calculator: [ClientFolder]/Brightly/Insurance Needs Calculator - [Client Full Name].xlsx
Results JSON: [ClientFolder]/Brightly/[Client Full Name]_inscalc.json
```

Ask the adviser: **"Are these inputs and results correct, or do you need to adjust any figures before I pass them to soatool?"**

If the adviser confirms, proceed to Step 7. If they want adjustments, apply them to the calculator manually or ask for the corrected value, re-run extract_results.py, and update the JSON.

---

## Step 6.5 — Log the run

Append one entry to the client's shared changelog (`[ClientFolder]/Brightly/changelog.json`
— read by `soa-compliance-check` later and shared with every other skill in the pipeline).
Write a JSON file and append it:

```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/inscalc_temp/[client]_changelog_entry.json"
```

**Log the run even if the calculator step failed.** If the LibreOffice
recalculation errors or the run stops before results are produced, still append an
entry with `status: "failed"` and the reason in `notes` — do not exit without
logging. On success use `status: "completed"`. A failed inscalc that never logs is
invisible to both `soa-compliance-check` and the audit dashboard.

Flag anything the adviser should be aware of — most runs have zero or one flag:

| Situation | severity | resolution |
|---|---|---|
| Gross income was composite free text (`income_from_freetext` flag set) | `material` | `applied` if the adviser confirmed the summed figure in Step 6, else `unresolved` |
| Appendix A direct method used (`--allow-appendix-a`) — Medicare levy omitted, ~2% figure difference | `critical` | `applied`, `resolved_by: "paraplanner_instruction"` (it requires explicit approval to reach this path at all — see Step 3) |
| LibreOffice recalculation failed and the run stopped before an adviser chose a path | `critical` | `unresolved` if reported but not yet resolved this run |

If none of these applied, `flags` is `[]`. This runs silently unless it errors — a
changelog write failure should never block the results JSON being handed to soatool.

**Release the run-queue slot from Step 0.5 now, before Step 7.** Always release it
here — success or failure, same "runs no matter what" rule as the changelog write
above — an un-released slot wedges the queue for every other skill on the machine.

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --end "<token from Step 0.5>"
```

---

## Step 7 — soatool integration

If the adviser wants to generate the SOA immediately after inscalc, or if soatool is being run separately, the results JSON path is passed to soatool via the `inscalc_output` config key:

```json
{
  "fact_finder": "/path/to/FactFinder.xlsx",
  "soa_template": "/path/to/SOA_Template.docx",
  "inscalc_output": "/tmp/inscalc_temp/[client]_inscalc_results.json",
  ...
}
```

soatool uses the inscalc JSON to populate `{{InsuranceNeedsAnalysis}}` in the SOA — the Needs Analysis section with the Life, TPD, and IP calculation tables.

Tell the user: "Done — inscalc complete. Results JSON is ready. Pass it to soatool via the `inscalc_output` key to auto-populate the Needs Analysis section in the SOA."

---

## Quality checks before declaring done

- Inputs match the FF (spot-check age, income, mortgage)?
- Sick leave value is in weeks (not hours)?
- Liquid savings is a dollar amount (not "Yes")?
- IP benefit period set correctly (from KYC note or adviser input)?
- All four tabs extracted (Life, TPD, IP, Trauma)?
- Results JSON includes `strategy_a` and `strategy_b` blocks?
- Strategy B life sum ≥ total debts (debt-clearing floor not breached)?
- Strategy B IP disclosures (90-day wait, 2-year benefit) present in JSON?
- Strategy B shortfall table present with gap amounts and percentages?
- Results JSON saved to both temp folder and client's Brightly folder?
- Calculator file saved to client's Brightly folder?
- Both strategies displayed to adviser for confirmation before soatool handoff?

---

## Appendix A — Direct calculation fallback (no LibreOffice)

If LibreOffice is unavailable, the script can calculate results directly in Python using the known formulas from the calculator. All calculations use 2025-26 ATO tax rates.

### After-tax income (ATO 2025-26 rates)

The calculator's AT income formula cannot be perfectly reverse-engineered from the two known data points (Liam: $130k → $97,612; Sophie: $182.5k → $129,987). The AT income value is pre-computed in the FF's `Insurance Inputs` sheet row 4 — **always read it from there instead of recalculating**. The formula below is used only in the Appendix A fallback path.

```python
def calc_at(gross):
    """
    ATO 2025-26 rates + LITO.
    LITO is capped at the actual tax liability (cannot create a refund or
    boost income above gross). This is critical for the Trauma tab partner
    income calculation where the input is very small (monthly gross passed
    as if it were annual).
    """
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
    effective_tax = max(0, tax - lito)   # LITO cannot exceed tax owed — prevents $700 phantom income on $0 gross
    return max(0, round(gross - effective_tax, 2))
    # calc_at(0) correctly returns 0, not 700 — the Excel spreadsheet has this quirk but the Python fallback does not
```

### Child-raising cost lookup (Canstar Blue 2024 / AIFS)

Age bands: 0-4 → $15,000/yr; 5-12 → $12,000/yr; 13-17 → $13,500/yr; 18-21 → $9,000/yr

```python
def child_cost_to_21(current_age):
    # Only call this with a confirmed positive integer age from the FF.
    # Never pass 0 or None — a blank/missing child slot means no child, cost = 0.
    if current_age is None or current_age <= 0 or current_age >= 21:
        return 0
    total = 0
    for age in range(current_age, 21):
        if age <= 4:    total += 15000
        elif age <= 12: total += 12000
        elif age <= 17: total += 13500
        else:           total += 8000   # ages 18-20: $8,000/yr (NOT $9,000 — verified against both clients)
    return total

# Usage: only iterate over child ages that are explicitly present and positive
# child_ages = [a for a in raw_child_ages if isinstance(a, int) and a > 0]
```

### Life — Strategy A (DIME method)

**Updated 2026-09-17 (Tom's change).** Income replacement is now a flat
`years × gross` multiple — no PV/years-to-retirement discounting, which used to
produce million-dollar figures for younger clients. Default years is 5 (Fact
Finder D6), overridable per-client. Funeral/End-of-Life is now its own explicit
$25k line (previously folded silently into "E", which the appendix rewrite of
2026-09-16 had actually flagged and *removed* as a phantom allowance — it's back
now as a genuine, separate line item, not a re-introduction of that bug).

```python
life_years = life_income_replacement_years_override if life_income_replacement_years_override is not None else income_replacement_years_default  # default 5; NB `is not None`, not `or` — a legitimate 0-year override (debt-clearance-only) must not fall through to the default
i_income = annual_gross_income * life_years   # flat multiple, no PV discounting
funeral = 25000
e_expenses = sum(child_cost_to_21(a) for a in child_ages)   # education only now
# D = other_debts ONLY (mortgage is M, below) -- other_debts already excludes the
# mortgage (see extract_ff_inputs.py). D and M must never both carry the mortgage:
# that was a real, confirmed defect (fixed 2026-09-16) where the live template's
# "D" cell read Total Debts (mortgage included) AND a separate "M" cell added the
# mortgage again, ~doubling Life Strategy A for any client whose main debt was
# their mortgage. TPD has no separate Mortgage line so was never affected.
dime_subtotal = other_debts + i_income + outstanding_mortgage + e_expenses + funeral
# Less: Cash/Offset Account (inc. Super) -- changed 2026-09-17 from "Assets excl.
# Super" (cash + investments + other, no super) to cash + super only. The
# Appendix A fallback approximates this as liquid_savings + super (see the "Known
# limitations" note above -- liquid_savings isn't split into cash-only vs
# investments/other in the input schema, so this can overstate the deduction).
less_existing = existing_life_cover + super_available_to_dependants + liquid_savings
life_a = dime_subtotal - less_existing
# NOTE: no MAX(0, ...) floor as of 2026-09-17 -- pending with Tom (see above).
# validate_inscalc.py's V15_STRATEGY_A_NEGATIVE FAILs if this goes negative.
```

### TPD — Strategy A (Needs Checklist)

**Updated 2026-09-17.** Income replacement uses the same flat per-client years
default as Life (independently overridable). Home Modifications/Equipment is
$30,000 (matches the live TPD sheet — not $40,000).

```python
tpd_years = tpd_income_replacement_years_override if tpd_income_replacement_years_override is not None else income_replacement_years_default  # default 5; `is not None`, not `or`, so a 0-year override survives
income_component = annual_gross_income * tpd_years
tpd_a = outstanding_mortgage + other_debts + income_component + 50000 + 30000 - existing_tpd_inside - existing_tpd_outside - liquid_savings
# 50000 = medical/rehab assumption; 30000 = home/vehicle mods assumption (not 40000)
# NOTE: no MAX(0, ...) floor as of 2026-09-17 -- same pending-with-Tom caveat as Life.
```

### Income Protection

```python
monthly_gross = annual_gross_income / 12
monthly_benefit_70 = monthly_gross * 0.70
# Marginal rate lookup — 2025-26 ATO rates
if annual_gross_income <= 45000:    marginal = 0.15
elif annual_gross_income <= 135000: marginal = 0.30
elif annual_gross_income <= 190000: marginal = 0.37
else:                               marginal = 0.45
after_tax_benefit = monthly_benefit_70 * (1 - marginal)
recommended_benefit = max(0, monthly_benefit_70 - existing_ip_monthly)
# Waiting period — sick leave weeks → calendar days → NEAREST standard option
# (tie → shorter wait). e.g. 40 sick days = 8 weeks = 56 calendar days → 60 days.
cal = weeks_sick_leave * 7
if cal <= 45:      waiting = "30 days"
elif cal <= 75:    waiting = "60 days"
elif cal <= 135:   waiting = "90 days"
elif cal <= 272.5: waiting = "6 months"
elif cal <= 547.5: waiting = "1 year"
else:              waiting = "2 years"
```

### Trauma — Strategy A (Recovery Cost method)

```python
# IMPORTANT: The Trauma tab receives partner income as MONTHLY gross (= annual/12),
# but the tab's AT formula treats it as if it were ANNUAL gross.
# Replicate this quirk exactly to match calculator output.
recovery_months = 6  # assumption
monthly_living_expenses = gross_at / 12
living_expenses_recovery = monthly_living_expenses * recovery_months
p_trauma_input = partner_annual_gross / 12          # monthly gross passed to Trauma tab
p_trauma_at = calc_at(p_trauma_input)               # AT on that small "annual" value — capped at income
less_partner = (p_trauma_at / 12) * recovery_months # monthly × recovery months
trauma_a = max(0, 65000 + 15000 + living_expenses_recovery - less_partner + 40000 + 100000 - liquid_savings - existing_trauma_cover)
# 65000 = out-of-pocket medical assumption; 15000 = ongoing treatment; 40000 = mods; 100000 = debt buffer
```
