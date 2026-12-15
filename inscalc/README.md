# inscalc — Insurance Needs Analysis Calculator

Automates the Insurance Needs Analysis Calculator for Brightday clients. Reads a Fact Finder spreadsheet (and optionally a KYC File Note), populates the blank calculator template, recalculates it, and extracts cover recommendations for Life, TPD, Income Protection, and Trauma Insurance.

Output is a filled calculator Excel file and a structured JSON that feeds directly into the **soatool** skill to auto-populate the Needs Analysis section of the SOA.

---

## Inputs

| File | Required | Source |
|---|---|---|
| Fact Finder (`.xlsx`) | Yes | Client's SharePoint `Fact Finder\` subfolder |
| Insurance Needs Calculator template (`.xlsx`) | Yes | Templates folder on OneDrive |
| KYC File Note (`.docx`) | No | Client's SharePoint folder root — provides IP benefit period |

---

## Outputs

| File | Location |
|---|---|
| Filled calculator | `[ClientFolder]\Brightly\Insurance Needs Calculator - [Client Full Name].xlsx` |
| Results JSON | `[ClientFolder]\Brightly\[Client Full Name]_inscalc.json` |

---

## Scripts

| Script | Purpose |
|---|---|
| `extract_ff_inputs.py` | Reads FF `Insurance Inputs` sheet → outputs inputs JSON |
| `extract_kyc_ip.py` | Reads KYC File Note → extracts IP benefit period |
| `populate_inscalc.py` | Copies blank template → populates input cells |
| `extract_results.py` | Reads recalculated calculator → outputs results JSON |
| `validate_inscalc.py` | **Integrity gate** — hard-fails on Excel errors / bad inputs, forces adviser confirmation on over-/under-insurance judgement calls; merges a `validation` block into the results JSON (see SKILL.md Step 5.5) |

Install Python dependencies:

```bash
pip3 install python-docx python-calamine openpyxl
```

LibreOffice is required for formula recalculation. If unavailable, the `extract_results.py` script falls back to direct Python calculation using ATO 2024-25 tax rates.

---

## soatool integration

Pass the results JSON to soatool via the `inscalc_output` config key:

```json
{
  "fact_finder": "...",
  "soa_template": "...",
  "inscalc_output": "C:\\Users\\info\\Downloads\\inscalc_temp\\[client]_inscalc_results.json"
}
```

soatool uses the JSON to populate `{{InsuranceNeedsAnalysis}}` in the SOA with the full Life / TPD / IP calculation table.

---

## Installing on Brightly

```bash
cp -r inscalc/ ~/.openclaw/skills/inscalc/
pip3 install -r ~/.openclaw/skills/inscalc/requirements.txt
openclaw gateway restart
```

---

Brightday Australia · ABN 45 674 252 905 · Internal Use Only
