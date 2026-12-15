# soa-compliance-check — SoA Pre-Lodgement Compliance QA (Brightday / Banyan)

A structured pre-lodgement quality-assurance pass over a **finished Statement of Advice (SoA)**, tuned to Brightday's advice process, document templates, and product set. It compares the SoA against its source of truth (KYC file note + fact-finder spreadsheet) **and** against itself, then applies advice-specific logic — risk-profile vs recommended model, insurance needs and underwriting, SIS beneficiary eligibility, fees and affordability, and a catalogue of recurring template defects.

The goal is to let a paraplanner catch and fix their own errors **before** the document goes to a reviewer or Responsible Manager. It **flags issues and suggests fixes for a human to apply** — it never edits the live document, never approves advice, and never invents a client fact. Grounded in the best-interests framework (Corporations Act s961B / s961G / s961J), SIS beneficiary rules, and DBFO/FDS for ongoing fees.

---

## Triggering

Activate it from Teams with **"run the qacheck on [client name]"** (variants:
`qacheck [name]`, `QA [name]'s SoA`, `compliance check [name]`, `check [name]'s
advice`). Given a client name, Brightly locates that client's SoA (in their
`Brightly/` subfolder), KYC File Note (client-folder root), and Fact Finder
(`Fact Finder/` subfolder) automatically — see `SKILL.md` Step 0.

---

## Inputs

Brightday files usually arrive as a set of three:

| File | Required | Role |
|---|---|---|
| SoA — `<Name>_SoA_draft.docx` (or `_final`) | Yes | The document under review |
| KYC file note — `<Name>_KYC_File_Note.docx` | Strongly recommended | Primary source of truth: scope, risk profile, insurance instructions, estate intentions, fees |
| Fact-finder — `<Name>.xlsx` | Strongly recommended | Needs-analysis inputs (`Insurance Inputs` sheet), risk-profile responses, fact-find data |

Without the KYC/spreadsheet the skill can still run internal-consistency and template-defect checks, but cannot verify faithfulness to instructions — it will say so.

---

## Output

The skill checks **only the SOA Draft** (the file labelled `SOA Draft` / `SOA_Draft_*` in the client folder — never a FINAL) and writes **two "Draft Checked" files into that client's `Brightly/` folder**, leaving the original draft untouched and never producing a FINAL SoA (the paraplanner/adviser does that after reviewing these):

| File | What it is |
|---|---|
| `SOA_Draft_Checked_<Client>_<date>.docx` | A **marked-up copy** of the draft — each flagged paragraph highlighted (Critical red / Material yellow / Minor green) with a colour-coded "⚑ Brightly QA" note above it stating the issue and the suggested fix. Produced by `scripts/annotate_soa.py`; refuses to overwrite the original or write a "FINAL". |
| `SOA_Draft_Checked_Report_<Client>_<date>.md` | The full **findings report** (`.docx` too if pandoc is available) — verdict, findings by tier with fixes, a Suggested-edits worklist, and a paraplanner "please fix" note. |

Both are triaged **Critical / Material / Minor**, and **every finding carries a suggested Fix**, labelled by the scrutiny it needs:

| Label | Meaning |
|---|---|
| `[safe to apply]` | Deterministic — exact corrected text/number (placeholder, typo, arithmetic, fee-cap) |
| `[confirm value]` | Value known and its governing source named, but confirm before locking in |
| `[reword]` | Replacement prose, usually from the fix library |
| `[adviser decision]` | Genuine best-interests judgment — 2–3 options + the test to meet, never picked for them |
| `[confirm with client/adviser]` | Needs input the file doesn't hold — states exactly what and from whom |

The report ends with a consolidated **Suggested edits (for review)** worklist (mechanical edits kept separate from decisions) and a paraplanner-ready "please fix" note.

### QA Pre-Vet Report (committee-approved)

A **third** output — the structured pre-vet report the compliance committee signed off — goes into the client's **`Compliance/`** subfolder (separate from the `Brightly/` findings set):

| File | What it is |
|---|---|
| `QA_PreVet_<Client>_<date>.html` (+ `.pdf` via LibreOffice) | The **QA Pre-Vet Report** — a matrix of the four advice gates (G1–G4) against three rising standards layers: **Legal Requirement**, **Banyan Standards** (Banyan Compliance Manual v2.5), and **The Brightday Way**. Each check shows a result (PASS / QUERY / FAIL / CONFIRMED), its legal/licensee reference, the evidence file relied upon, and any note; with a summary matrix, per-gate confirmation dates, an overall result, and a Responsible Manager sign-off block. On a re-check it also renders the **adviser/RM response loop** — each finding's disposition (fixed / justified in SOA / waived / upheld / open), a response ledger, and a disposition-adjusted "effective" result that gates sign-off (see SKILL.md Step 8). |

The check set is **locked** in `references/prevet_checks.json` (46 enabled checks; committee sign-off is the source of truth — AML/CTF, TFN and special-needs accommodations are defined but disabled, and no check is duplicated across layers). Regenerate it with `scripts/gen_schema.py` only after a committee change. See `SKILL.md` step 7.

---

## Scripts

| Script | Purpose |
|---|---|
| `scripts/extract_advice_doc.py` | Renders the SoA to per-page text (keyed to the document's own footer page numbers) + clean markdown, renders the KYC to markdown, dumps the fact-finder's `Insurance Inputs` / `Risk Profile` sheets, and prints an automatic scan (placeholders, contamination, numeric inventory). |
| `scripts/annotate_soa.py` | Produces the marked-up "Draft Checked" copy: takes the original draft + a findings JSON and writes a highlighted, annotated copy to the Brightly folder. Never overwrites the original; refuses "FINAL" output names. |
| `scripts/build_prevet_report.py` | Renders the **QA Pre-Vet Report** (HTML) from `references/prevet_checks.json` + a per-client results JSON. Self-contained and brand-styled; convert to PDF with LibreOffice. See `references/example_results.json` for the results structure. |
| `scripts/gen_schema.py` | Regenerates `references/prevet_checks.json` (the locked check set). Edit only to apply a committee-approved change. |

```bash
python3 scripts/extract_advice_doc.py "<SoA.docx>" \
    --kyc "<KYC.docx>" --xlsx "<Name.xlsx>" --out /tmp/soa \
    --expect Hostplus Marcus --forbid "Prime Super" Naomi
```

Install Python dependencies:

```bash
pip3 install -r requirements.txt
```

The script also expects `libreoffice`/`soffice` (docx→pdf) and `pandoc` (docx→markdown) on the system. It **degrades gracefully**: a PDF supplied directly skips conversion; if `pypdf` is missing it falls back to `pdftotext`; the LibreOffice call retries with an isolated user profile if the first attempt hits the common lock/profile error.

---

## Reference material

Load per domain — the workflow (in `SKILL.md`) runs them in order:

| Reference | Covers |
|---|---|
| `known-template-defects.md` | The "check every time" catalogue of ~12 recurring template-level defects. **Run first.** |
| `risk-profile-and-scope-checks.md` | Assessed profile vs recommended model, adviser overrides, allocation vs tolerance, scope integrity, KYC↔SoA faithfulness, contamination. |
| `insurance-checks.md` | Sum insured vs target and needs analysis, IP↔TPD interaction, linked Life/TPD, health/underwriting, replacement, feature-vs-premium. |
| `estate-checks.md` | SIS dependant eligibility decision tree, LPR + will route, de facto cohabitation, split %, binding non-lapsing, death-benefit tax. |
| `fees-and-affordability-checks.md` | Fee cap arithmetic, all-in cost vs value, the affordability test. |
| `suggesting-fixes.md` | The fix doctrine (suggest-don't-impose, the taxonomy, how to present a fix). |
| `fix-library.md` | House-standard replacement wording for the recurring defects. |
| `brightday-context.md` | Products (Pearl X / Plus / Lite, DASH, MDA vs SAA), risk tiers, needs-analysis methods, fee structure. |
| `worked-examples.md` | Anonymised real defects. |

---

## Installing on Brightly

```bash
cp -r soa-compliance-check/ ~/.openclaw/skills/soa-compliance-check/
pip3 install -r ~/.openclaw/skills/soa-compliance-check/requirements.txt
openclaw gateway restart
```

---

Brightday Australia · ABN 45 674 252 905 · Internal Use Only
