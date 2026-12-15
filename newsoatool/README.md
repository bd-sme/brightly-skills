# brightly-skills · soatool
### Brightday Australia — OpenClaw Skill

---

## What This Does

An OpenClaw skill for Brightly that generates Statement of Advice (SOA) and Ongoing Fee Agreement (OFA) draft documents for Brightday Australia advisers.

Brightly reads a completed Fact Finder (`.xlsx`) and optionally a KYC File Note (`.docx`), then populates an SOA template (`.docx`) with all mapped client data inserted in **red font** for mandatory adviser review. Unmapped codes (e.g. `{{SuperGoal}}`, `{{NeedsAnalysisLifeInsurance}}`) remain as raw `{{code}}` text for manual completion.

---

## Skill Directory Structure

```
soatool/
├── SKILL.md                ← OpenClaw skill definition (required)
├── soatool.py              ← Python processor (CLI entry point)
├── scenario_library.docx   ← Bundled scenario content library
├── requirements.txt        ← Python dependencies
└── README.md
```

---

## Installation

**1. Place the skill directory in your OpenClaw skills path:**

```
~/.openclaw/skills/soatool/
```

**2. Install Python dependencies (one-time):**

```bash
pip3 install python-docx python-calamine
```

**3. Reload Brightly** (`/new` in chat or `openclaw gateway restart`).

---

## Usage

Talk to Brightly naturally:

> "Generate an SOA for Avery Ashdown using the fact finder in my OneDrive."

> "Process the SOA — the fact finder is at ~/OneDrive/Clients/Ashdown/FF_Smith.xlsx"

> "Extract the KYC note data from ~/Desktop/KYC_Smith.docx"

Brightly will locate the files, ask you to confirm the adviser options (risk profile, scenario, section toggles), then generate and save the completed draft.

---

## Direct CLI Usage

```bash
# Extract KYC note data (prints JSON):
python3 soatool.py --extract-kyc --kyc-note path/to/kyc.docx

# Generate SOA from config:
python3 soatool.py --config path/to/config.json
```

### Config JSON format

```json
{
  "fact_finder":    "/path/to/FactFinder.xlsx",
  "soa_template":   "/path/to/SOA_Template.docx",
  "kyc_note":       "/path/to/KYC_FileNote.docx",
  "ofa_template":   "/path/to/OFA_Template.docx",
  "risk_profile":   "Balanced",
  "scenario":       "2",
  "rollover_type":  "Full",
  "no_insurance":   false,
  "no_trauma":      false,
  "no_salsac":      false,
  "insurance_only": false,
  "goals": {
    "super":            "",
    "insurance":        "",
    "salary_sacrifice": "",
    "estate_planning":  "",
    "retirement":       ""
  },
  "output_dir": "/path/to/output"
}
```

`kyc_note` and `output_dir` are optional. `ofa_template` is also optional — when omitted, the bundled `Ongoing Fee Agreement and Consent Form BDA.docx` is used automatically, so an OFA draft is generated alongside every SOA. `soa_template` likewise defaults to the bundled `Master_SOA_Template.docx`. If `output_dir` is omitted, output saves to the Fact Finder's directory.

---

## Risk Profiles

- High Growth
- Growth
- Balanced
- Moderately Conservative
- Conservative

## Insurance Scenarios

| # | Description |
|---|---|
| 1 | Has group insurance, wants underwritten insurance |
| 2 | Has underwritten insurance, wants new underwritten insurance |
| 3 | Has underwritten insurance, wants to maintain underwritten insurance |
| 4 | No insurance, wants underwritten insurance |
| 5 | No insurance, doesn't want insurance |
| 6 | Has group insurance, doesn't want new insurance |
| 7 | Has underwritten insurance, wants to amend / review |

---

## Auto-Populated Fields (inserted in red)

| Code | Source |
|---|---|
| `{{ClientFullName}}` | FF rows 11+13 |
| `{{ClientFirstName}}` | FF row 11 |
| `{{ClientDOB}}` | FF row 15 |
| `{{ClientAddress}}` | FF rows 18–21 |
| `{{ClientPhone}}` | FF row 16 |
| `{{ClientEmail}}` | FF row 17 |
| `{{ClientOccupation}}` | FF row 28 |
| `{{ClientSalary}}` | FF row 32 |
| `{{fld_SuperContribution}}` | FF row 32 × row 34 |
| `{{fld_SalarySacrifice}}` | FF row 35 |
| `{{CurrentSuperFunds}}` | FF row 92 across fund cols |
| `{{fld_CurrentSuperannuationBalance}}` | Sum of FF row 94 |
| `{{CurrentLifeInsurance}}` | FF row 102 across funds |
| `{{CurrentTPDInsurance}}` | FF row 103 across funds |
| `{{CurrentIncomeProtectionPerMonth}}` | FF row 104 across funds |
| `{{CurrentIncomeProtectionWaitingPeriod}}` | FF row 105 across funds |
| `{{CurrentIncomeProtectionBenefitPeriod}}` | FF row 106 across funds |
| `{{CurrentSuperPremiums}}` | FF row 107 across funds |
| `{{TotalAssetValue}}` | Sum of assets (ex-super) |
| `{{TotalLiabilityValue}}` | Sum of all debts |
| `{{RetirementAge}}` | FF row 8 or 9 |
| `{{CurrentAge}}` | Calculated from DOB |
| `{{CurrentDate}}` | System date |
| `{{BindingDeathNominee}}` | FF row 63 across fund cols |
| `{{CurrentRiskProfile}}` | Adviser selection |
| `{{zzz}}` / `{{zzzMonthly}}` | 1.1% of super balance, capped $10,000 p.a. |
| `{{100%ofSuperBalance}}` etc. | Upfront fee breakdown (min $4,950, 3.3% of balance) |
| `{{InflationGrowthTable}}` | 4×6 projection table: balance at retirement across 4 inflation scenarios (0%, 2.5%, 2.75%, 4%) × 6 return rates (2.5%–15%). Derived from current super balance, retirement age (FF rows 8–9), and current age (calculated from DOB). Years = floor(retirement_age − current_age). Net rate = gross × 0.85 − 1% fee − inflation. |
| `{{PersonalDeductibleContributions}}` | FF row 36 |
| `{{NonConcessionalContributions}}` | FF row 37 |
| OFA date codes | Calculated from today +2 days / +12 months / +150 days |

---

## Conditional Block Logic

| Condition | Trigger |
|---|---|
| `DeleteIfAgeGreaterThan55` | Client age ≥ 55 |
| `DeleteIfAgeLessThan55` | Client age < 55 |
| `DeleteIfBalanceBelow450k` | Total super < $450,000 |
| `DeleteIfConcessionalWithinCap` | SG + salary sacrifice + personal deductible contributions within this year's concessional cap (or no salary on file) — removes the "expected to exceed the cap" disclaimer |
| `DeleteIfNoCurrentInsurance` | FF row 100 — no insurance in fund |
| `DeleteIfNoInsuranceAdvice` | No Insurance Advice toggle |
| `DeleteIfNoScopedTrauma` | No Trauma Advice toggle |
| `DeleteIfNoSalarySacrificeAdvice` | No Salary Sacrifice toggle |
| `DeleteIfInsuranceOnlyClient` | Insurance-Only Client toggle |
| `DeleteIfNoScopedInsurance` | Scenario 5 or 6 selected |
| `DeleteIfNoDebts` | No liabilities detected |
| `DeleteIfClientHasDebts` | Liabilities > $0 |
| `DeleteIfOneSuperFund` | Only one fund detected |
| `DeleteIfFullRollover` / `DeleteIfPartialRollover` | Rollover type selection |
| `DeleteScenario1`–`DeleteScenario7` | Non-selected scenario blocks |

---

## Unmapped Codes (remain as raw `{{code}}`)

Goals, needs analysis figures, salary sacrifice tables, super fund performance tables, specific insurance recommendation codes, and all scoped insurance conditional tags.

---

## Compliance Notice

This tool generates a draft SOA only. All auto-populated content is flagged in red and must be reviewed and approved by a licensed financial adviser before any document is issued to a client. Brightday Australia ABN 45 674 252 905.
