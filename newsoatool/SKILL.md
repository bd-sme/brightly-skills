---
name: newsoatool
description: >
  Next-generation Statement of Advice (SOA) / Ongoing Fee Agreement (OFA) generator for
  Brightday Australia, built on the ONE master template + component libraries (replaces the
  per-platform/per-profile template matrix). Trigger it whenever someone says
  "run newsoatool on [client]", "newsoatool [client]", or asks to generate/produce/draft an
  SOA, OFA, or advice document with the new/master-template engine. It reads the client Fact
  Finder, KYC File Note, inscalc needs-analysis and OMNILife quote; auto-builds the risk
  allocation, holdings, performance, fee and needs-analysis tables; resolves platform/model
  wording and scenario/conditional content; and emits Word-valid output. Only genuine
  adviser-completion prompts are shown in red — resolved data renders normally. This is the
  "newsoatool" skill; the older per-template generator remains available as "soatool".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
---

# newsoatool — Brightday Australia (master-template SOA engine)

> **Advice documents are Calibri.** Every SOA and ROA is set entirely in Calibri, including any part you write or edit by hand. The scripts enforce it on save (`shared/house_font.py`). The OFA and other non-advice documents keep their own fonts.

Use this skill when asked to **"run newsoatool on [client]"** (or "newsoatool [client]"), or to
generate, produce, draft, or process a Statement of Advice, SOA, OFA, or advice document using
the new master-template engine. Also use when asked to read or extract data from a KYC File Note.
The older matrix-template generator is still available under the name **soatool**; prefer
**newsoatool** unless the user explicitly asks for the old "soatool".

**OFA terminology:** "OFA", "ongoing fee arrangement", "ongoing services agreement", and "ongoing fee agreement" all refer to the same document and are treated identically throughout this skill.

**Model names in client documents:** only **Pearl Lite**, **Pearl X** and **Pearl Plus**. SAA / DAA are DASH and fact-sheet labels (Pearl X (SAA) = Pearl Lite; Pearl X (DAA) = Pearl X) and must never appear in an SOA, ROA or OFA (Brightday, 2026-11-06; qacheck `E4` flags them).

---

## Dependencies

Before first use, check that the Python libraries are installed. If not, install them:

```bash
pip3 install python-docx python-calamine
```

The processor will also check at runtime and print an install hint if dependencies are missing.

### One-time setup — pin the shared template folders (prevents cloud-only failures)

The Pearl fact-sheet PDFs, the master template, and the allocation spreadsheet are a
small, fixed, shared set that every run reads. If OneDrive keeps them **cloud-only**
("Files On-Demand"), headless reads fail and the SOA silently falls back to the
template's default fact-sheet image. Prevent this once, on <ops-host>, by pinning the
folder so its bytes are always local:

- In **Finder**, right-click `Admin ( Do Not Touch )/Templates/Pearl Factsheets` (and
  the `Finalised Templates` folder) → **"Always Keep on This Device."**
- Do the same for `Admin ( Do Not Touch )/Templates/SOA Tables (Needs analysis is here)`,
  which holds the live Portfolio Holdings workbook (below).

### Portfolio holdings — the live workbook (2026-10-20)

**DASH minimum cash (2026-11-09):** the holdings table keeps **Platform Cash** at no less than the DASH
Super Simplifier minimum Cash Account balance — the **greater of 2% of the DASH account or $2,000**
(DASH PDS, 1 Oct 2026). When the model's Platform Cash weight falls short (e.g. 1.6% in High Growth /
High Conviction, or any small rollover), Platform Cash is set to that minimum and every other security
is rebalanced pro rata to its model weight; the column still reconciles to the balance to the cent.
When that happens, a **"*Note on cash"** paragraph goes straight under the table (adviser wording, 10 Nov 2026) with the client's DASH balance, the minimum applied, its % of the account and the model name (e.g. Pearl Lite High Conviction). No note when the model's own Platform Cash already meets the minimum.

The model holdings table (`{{ModelHoldingsTable}}`) reads the **latest dated
`Portfolio Holdings <Month> <Year>.xlsx`** directly in
`Admin ( Do Not Touch )/Templates/SOA Tables (Needs analysis is here)/` — currently
**`Portfolio Holdings Sep 2026.xlsx`** (adds the Pearl Plus Ethical models; Ooria → Cuscal).
`build_holdings.py` picks it automatically, so next month's `Portfolio Holdings Oct 2026.xlsx`
is used as soon as it is saved there with that name. It ignores `Archive/`, `… - Copy`, Excel
lock files and `Brightday Melbourne Portfolio Holdings.xlsx`. The run prints
`[holdings] using <path>`; quote that file in the run report. If the live workbook can't be
read (not synced, open and locked in Excel), it falls back to the bundled
`newsoatool/Portfolio Holdings.xlsx` (a copy of the Sep 2026 workbook) and says so — refresh
the bundled copy whenever a new month's workbook is published. Overrides:
`BRIGHTDAY_HOLDINGS_XLSX` (one exact file) or `BRIGHTDAY_SOA_TABLES` (the folder).


This is the durable fix for the fact-sheet issue; the runtime hydration below is the
safety net for client files that can't be pinned ahead of time.

---

## Workflow

### Step 1 — Locate the files

⚠️ **OneDrive "Files On-Demand" (cloud-only files).** OneDrive lists files whose bytes
are **not** on local disk (cloud-only placeholders). They show up in `ls`/`glob`, but a
headless read (PyMuPDF, python-docx, python-calamine) gets a stub or raises
`EDEADLK` ("Resource deadlock avoided"). **Do not improvise ad-hoc Python file-read
workarounds** — the processor now hydrates its own inputs automatically (see below). If
you must hydrate a file yourself during discovery, use the documented nudge: `open` its
**containing folder** in Finder, `sleep 5`, then retry — never write low-level
`O_RDONLY`/`open()` hacks.


You need the following files. If paths are not provided, search OneDrive using the standard Brightday paths below. Confirm all paths before proceeding.

**Standard OneDrive paths:**
- **SOA / OFA Templates:** `/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Admin ( Do Not Touch )/Templates/Finalised Templates`
  - OFA template filename: `Ongoing Fee Agreement and Consent Form BDA.docx` (also referred to as ongoing fee arrangement / ongoing services agreement / ongoing fee agreement)
- **Client files (Fact Finder, KYC):** `/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/<ClientName>/`

Search the Finalised Templates folder for the appropriate `.docx` template. Search the client's subfolder within Client Folders for the Fact Finder and KYC File Note.

**SharePoint link resolution:**
If a SharePoint URL (`<tenant>.sharepoint.com/sites/<site>`) is provided instead of a local path, resolve it using this mapping:

| SharePoint library | Local path |
|---|---|
| `Admin ( Do Not Touch )` | `/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Admin ( Do Not Touch )/` |
| `Client Folders` | `/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/` |

You do not need to fetch the SharePoint URL — just translate it to the local synced path above.

| File | Required | Format | Purpose |
|---|---|---|---|
| Fact Finder | Yes | .xlsx | Client data spreadsheet (must have a "Fact Finder" sheet tab) |
| SOA Template | Yes | .docx | Word template containing `{{code}}` placeholders. Defaults to the bundled `Master_SOA_Template.docx`. |
| KYC File Note | No | .docx | Pre-fills risk profile, scope flags, and client goals |
| OFA Template | No | .docx | **Bundled — an OFA is generated alongside every SOA by default** (new business always has an ongoing fee arrangement). The skill ships `Ongoing Fee Agreement and Consent Form BDA.docx` and uses it automatically; you do not need to supply one. Set `ofa_template` in the config to override with a different template, or point it at a non-existent path to skip. Also referred to as ongoing fee arrangement, ongoing services agreement, or ongoing fee agreement. |

### Step 2 — Extract KYC data (if a KYC note is available)

If the user provides or you locate a KYC File Note, run this first to extract adviser-ready data:

```bash
python3 soatool.py --extract-kyc --kyc-note "/absolute/path/to/kyc_note.docx"
```

Run this with `workdir` set to this skill's directory. The command prints JSON to stdout:

```json
{
  "risk_profile": "Balanced",
  "scope": {
    "super": "in",
    "insurance": "out",
    "salary_sacrifice": "in",
    "estate_planning": "in",
    "retirement": "in"
  },
  "goals": {
    "super": "Client goal text...",
    "insurance": "",
    "salary_sacrifice": "Client goal text...",
    "estate_planning": "",
    "retirement": "Client goal text..."
  },
  "meta": {
    "client_name": "Avery Ashdown",
    "adviser": "John Adviser",
    "meeting_date": "01/05/2026",
    "platform": "Netwealth",
    "model": "..."
  }
}
```

**⚠️ Critical — "not in scope" raw text check:** After running `--extract-kyc`, also read the raw KYC note text and search for the phrase **"not in scope"** (case-insensitive). If that phrase appears near "salary sacrifice", "personal contributions", "personal super contributions", or "concessional contributions", treat `salary_sacrifice` as `"out"` regardless of what the JSON extractor returned. The same applies to insurance: if "not in scope" appears near "insurance" or "life cover", treat `insurance` as `"out"`. The raw text check always takes precedence over the extractor.

**⚠️ Critical — KYC corrections override the Fact Finder.** The KYC File Note is the later, verified record and often **corrects** figures that are stale in the Fact Finder (e.g. *"the $520 salary-sacrifice figure recorded in the Fact Finder appears to be outdated; the $50/fortnight (~$1,300 p.a.) figure should be treated as current"*, or an asset/income "not captured in the Fact Finder"). After extracting both, scan the raw KYC text for correction cues — **"outdated", "should be treated as current", "not captured in the Fact Finder", "incorrectly", "has since changed", "actually", "correction", "updated figure"** — and wherever the KYC explicitly supersedes a Fact Finder value, **use the KYC value** and carry it into the SOA. Never emit a figure the KYC has flagged as stale. If the two disagree and the KYC does not clearly resolve it, surface it as a red adviser-review prompt rather than silently picking one. (The KYC is the source of truth; the Fact Finder is raw input.)

**Advice-integrity rules** (apply on every run — surface each as a red adviser-review prompt where it bites):

- **Honour an insurance-scope override / unavailable cover.** If the KYC says "do not follow the standard insurance SOP" (e.g. affordability-first, keep existing cover, quote only a specific sum) or that a cover is **unavailable** (e.g. "no IP due to occupation rating"), do NOT run the full needs-analysis SOP and do NOT populate that cover as if recommended. Default to the client's stated cover, and state any unavailable cover as unavailable (with the reason) in Scope and Advice Limitations — never leave it as "being assessed".
- **The fee comparison must be all-in (RG97).** Any current-vs-proposed cost comparison must include the **ongoing adviser fee**, not just platform/product costs — or clearly label the adviser fee as additional and show the combined figure. Omitting it understates the switch cost and is misleading.
- **Projections use the actual all-in fee.** Retirement/balance projections must use the client's real all-in ongoing cost (platform + investment/ICR + adviser + any MDA), not a hardcoded 1%. If a fixed illustrative rate is used, disclose that it excludes those fees and show the effect at the real rate.
- **KYC corrections override the Fact Finder for ALL fields, not just figures.** The rule above applies to any value the KYC updates — address, name spelling, marital status, fund name/balance, beneficiary intent — not only dollar amounts. Never carry a Fact Finder value the KYC has superseded (e.g. a stale address on a consent form).
- **Affordability sense-check.** If the recommended insurance premium (after rebate) plus ongoing fees would exceed the client's net annual contributions — or send the super balance backwards year on year — surface a red affordability warning and do not present the premium as "manageable". Acute for small balances, no spare cash flow, or an unemployed/redundant client.
- **Articulate the value — don't assume it.** The recommended Pearl / MDA structure is dearer than the client's current fund; that step-up is the model, so the SOA must *make the case for it*, not gloss over it. In the super recommendation rationale, produce a **client-specific long-term-benefit narrative**: why this structure suits *this* client's growth goal and timeframe, what their current fund lacks, and what they gain — so the higher cost reads as justified value rather than an unexplained increase. "Price sensitivity" is answered here, in the document (the client will pay for advice they can see the value in) — **never** resolve it by recommending a cheaper option, and never justify the cost by asserting a fee attitude the file contradicts. Replace generic boilerplate value wording with the specific case for this client.
- **No dependants → no dependant language.** Where the client has no financial dependants, do not use "your family" / "your dependants" / "child-raising" wording, and never state that Life pays on a TPD event. Size Life on the debt + funeral need and word it around the client/estate.

Use this data to pre-fill Step 3 options. Show the user what was detected and ask them to confirm or adjust before generating.

### Step 3 — Confirm adviser options

Ask the user to confirm or provide each of the following. Pre-fill from KYC data where available.

**Risk Profile** (required — choose one):
- High Growth
- Growth
- Balanced
- Moderately Conservative
- Conservative

**Insurance Scenario** (required — choose one):
1. Has group insurance, wants underwritten insurance
2. Has underwritten insurance, wants new underwritten insurance
3. Has underwritten insurance, wants to maintain underwritten insurance
4. No insurance, wants underwritten insurance
5. No insurance, doesn't want insurance
6. Has group insurance, doesn't want new insurance
7. Has underwritten insurance, wants to amend / review

**Rollover Type** (optional):
- `Full` — keeps the full-rollover paragraph, removes the partial-rollover paragraph
- `Partial` — keeps the partial-rollover paragraph, removes the full-rollover paragraph
- Leave blank — keeps both paragraphs for the adviser to edit manually

**Where contributions go after a partial rollover** (`sg_destination`, optional). A partial
rollover keeps $10,000 in the old fund for its insurance; the SOA then has a "Contributions
and your retained … account" block covering where SG (and salary sacrifice) go, how that
account pays its premiums, the inactivity/opt-in safeguard, the yearly rollover of the excess
to DASH, and the client's concessional-cap position for the current year.
- **Default (leave blank): SG stays with the retained fund** — the adviser's standard
  (2026-10-29). Use this unless the KYC note or adviser says otherwise.
- `"dash"` — only when the KYC/adviser says SG goes to DASH: switches to the wording where
  premiums run the retained balance down, the client must opt in, and it's topped up at review.

The cap sentence uses the current financial year's cap (`CONCESSIONAL_CAPS` in soatool.py —
add each new year's figure every July) and the Fact Finder's salary × SG rate + salary
sacrifice + personal deductible contributions. Over the cap → the SOA states the excess and a
red adviser prompt to set out how it is managed (never invented). Report an over-cap result
to the paraplanner. No salary on file → the figure is a red adviser prompt.


**Choosing the practice (house rule, CLAUDE.md):** notes that say Prosperum (or Scott Brouwer / David Jennings) mean
`"practice": "prosperum"`; Brightday Australia or Thomas / Tom Strmecki mean Brightday. If the notes don't say, or say
both, ask the adviser or paraplanner before producing anything. `shared/practice.py` `detect(notes)` returns the key or
`None` (ask).

**Practice** (`practice`, optional). Which practice (Corporate Authorised Representative) the SOA is
for. Default `brightday`. `prosperum` uses `practices/prosperum/Master_SOA_Template.docx`
(Prosperum logo, details and colours, built from the Brightday master by
`tools/build_practice_templates.py`), recolours the generated tables and charts, and replaces any
Brightday text the scenario library inserts. Details live in `shared/practices.json`.
- For a Prosperum SOA, also set `adviser_name` (`Scott Brouwer` or `David Jennings`). Their ASIC
  number and email come from `shared/practices.json`; `adviser_arn` / `adviser_email` override.
  Without `adviser_name` the SOA shows a red `[adviser: adviser name]` prompt.
- Prosperum has no OFA template of its own yet, so no OFA is produced for it.
- After changing `Master_SOA_Template.docx` or `ROA_No_Change_Template.docx`, rebuild the practice
  templates (`python newsoatool/tools/build_practice_templates.py prosperum`);
  `tests/test_practice_templates.py` fails until you do.

**Section toggles** (all default to false — only set true if the adviser confirms):

| Toggle | Effect |
|---|---|
| `no_insurance` | Removes insurance advice sections |
| `no_trauma` | Removes trauma cover sections |
| `no_tpd` | Uses Life-only benefit wording instead of "Life and TPD" wording — set when TPD is **not** being recommended (e.g. unavailable on the client's occupation rating). Default false, since TPD is normally recommended alongside Life. |
| `no_salsac` | Removes salary sacrifice advice sections |
| `insurance_only` | Removes all non-insurance content |

**⚠️ Hard rule — scope toggles are non-negotiable:**
- If the KYC note shows `salary_sacrifice = "out"` (from the extractor OR from the raw "not in scope" check in Step 2), **always set `no_salsac = true`**. Do NOT include salary sacrifice or personal contributions sections. Do NOT ask the user to confirm this. Do NOT override it unless the user explicitly tells you to re-include salary sacrifice advice in this conversation.
- If the KYC note shows `insurance = "out"`, **always set `no_insurance = true`** by the same rule.
- Inform the user which toggles were auto-set from the KYC scope, but do not present them as questions.

**Client goals — two distinct uses, do not conflate them:**

1. **"Your Goals and Objectives" section (`{{YourGoalsAndObjectives}}`)** — pull the
   **verbatim dot points** from the KYC note's **Client Goals Summary** section and use
   them as-is. Do **not** substitute the per-topic goal text from the table below into
   this placeholder — it is a different section of the SOA with a different purpose
   (an upfront, client-recognisable summary in their own words), and swapping in the
   per-topic prose here loses that.
2. **Future Considerations section** — fed by the **per-topic goal fields** below (from
   KYC note if available; leave blank for manual adviser completion). This behaviour is
   unchanged.

| Key | SOA placeholder |
|---|---|
| `super` | `{{SuperGoal}}` |
| `insurance` | `{{InsuranceGoal}}` |
| `salary_sacrifice` | `{{SalarySacrificeGoal}}` |
| `estate_planning` | `{{EstatePlanningGoal}}` |
| `retirement` | `{{RetirementGoal}}` |

Recommendation sentences that quote a goal **inline** use a short clause instead of the full goal (`{{InsuranceGoalClause}}`, `{{SuperGoalClause}}`, `{{SalarySacrificeGoalClause}}`): "your goal of <goal>" when the goal is short and client-ready, otherwise "your insurance / superannuation / contribution goals outlined above". A long or flagged KYC narrative never lands mid-sentence; the standalone goal paragraphs still carry the full text (2026-11-10). Never put a bare `{{…Goal}}` inside a sentence in a template — use the clause.

If `inscalc_output` is provided in the config, the processor also reads the inscalc results JSON and populates:

| Key | SOA placeholder |
|---|---|
| Strategy A needs-analysis table + Strategy B comparison | `{{NeedsAnalysisTable}}` |
| Strategy B table only (alternate placement) | `{{NeedsAnalysisTableB}}` |
| Strategy A assessed life cover (summary) | `{{NeedsAnalysisLifeInsurance}}` |
| Strategy A assessed TPD cover (summary) | `{{NeedsAnalysisTPD}}` |
| Strategy A assessed IP monthly benefit (summary) | `{{NeedsAnalysisIP}}` |
| Strategy A assessed trauma cover (summary) | `{{NeedsAnalysisTrauma}}` |
| Strategy B life sum insured (summary) | `{{NeedsAnalysisLifeB}}` |
| Strategy B TPD sum insured (summary) | `{{NeedsAnalysisTPDB}}` |
| Strategy B IP benefit / terms (summary) | `{{NeedsAnalysisIPB}}` |
| Strategy B trauma status (summary) | `{{NeedsAnalysisTraumaB}}` |

**`{{NeedsAnalysisTable}}` renders two tables back-to-back:**

1. **Strategy A — Comprehensive (recommended).** The existing full needs-analysis table: Life Insurance (Capital Needs method), TPD, Income Protection, and Trauma (when in scope). Figures are the calculator's assessed need — Strategy A is always the recommendation.

2. **Strategy B — Price-Sensitive Alternative (not recommended).** A lean comparison table showing the alternative structure: Life = total debts + $50,000 (linked to TPD), TPD = total debts + $50,000 (linked to Life), IP = same monthly benefit at 90-day waiting period / 2-year benefit period, Trauma = Deferred. Each line shows the Strategy B amount and the gap vs Strategy A (dollar and percentage). Followed immediately by the two mandatory IP self-insurance disclosure paragraphs (90-day and 2-year).

**`{{NeedsAnalysisTableB}}`** renders Strategy B only — use this when the template places Strategy A and B in different sections. If the template only has `{{NeedsAnalysisTable}}`, both strategies render together under that marker.

**Strategy B is always produced.** No premium ceiling or adviser flag is needed — it is always shown alongside Strategy A so the client can compare the comprehensive option with the affordable alternative. Strategy A remains the recommendation; Strategy B is never silently presented as the default.

If `inscalc_output` is not provided, all `{{NeedsAnalysis*}}` placeholders remain as raw codes for manual completion.

**⚠️ Honour the inscalc integrity gate.** Before using the needs-analysis figures, read the `validation` block in the inscalc results JSON (added by inscalc's `validate_inscalc.py`). **If `validation.status == "FAIL"`, do not build the SOA on those figures** — stop and tell the user the needs analysis failed its integrity gate (list the `FAIL` flags); the calculator must be fixed and inscalc re-run first. For each `CONFIRM` flag (e.g. income-replacement Life without a confirmed dependant, or a sole-provider income-replacement decision), surface it as a **red adviser-review prompt** in the needs-analysis section rather than silently adopting the figure. Never present an over-/under-insurance figure the gate flagged without the adviser's recorded decision.

Goals with empty text remain as raw `{{code}}` placeholders in the output for the adviser to complete manually.

### Step 3.5 — Pre-generation review (Brightly suggestions)

After confirming adviser options and before building the config, review the collected data — Fact Finder, KYC note, and confirmed decisions — for anything that looks incomplete, inconsistent, or worth raising with the paraplanner.

**What to look for:**
- Values that seem inconsistent with other data (e.g. income in Fact Finder doesn't match KYC note, or listed dependants don't match family situation)
- Empty or placeholder goals where you have enough context to draft something meaningful
- Risk profile or insurance scenario that may not match the client's stated objectives
- Obvious data entry issues (e.g. $0 balance where a figure was expected, or a date that looks wrong)
- Anything flagged as "TBD" or left blank that the paraplanner may have forgotten to fill in

**Conversation format:**
Present a brief summary of what you found. For each issue, ask the paraplanner to confirm or correct it before generating. Keep it conversational — ask one or two things at a time, not a long list. Once resolved, note the confirmed value or alternative.

**Example:**
> I noticed the client's income is listed as $95,000 in the Fact Finder but the KYC note mentions a recent promotion — should I update this to a different figure before generating?
> Also, the retirement goal is blank — from the KYC I can see the client wants to retire at 65 with enough to maintain their current lifestyle. Should I use that as the goal text?

**After the conversation is complete**, write confirmed suggestions to `/tmp/brightly_suggestions.json`. The format maps each template `{{code}}` name (without the braces) to a suggested alternative value or note for the adviser:

```json
{
  "ClientIncome": "Update to $105,000 — client received promotion per KYC note",
  "RetirementGoal": "Retire comfortably at age 65, maintaining current lifestyle and travel plans"
}
```

If you have no suggestions after reviewing the data, write an empty object `{}` or skip this file entirely.

When suggestions are saved, add `"brightly_suggestions": "/tmp/brightly_suggestions.json"` to the config in Step 4. The processor will then:
- Show the auto-populated value in **red** (as normal)
- Show the Brightly suggestion in **blue** immediately after it in the same field

This gives the adviser both versions side by side to review — they keep or amend whichever is appropriate. Blue text is Brightly's suggestion only and must be reviewed before the document is issued.

If there are no suggestions, omit `brightly_suggestions` from the config entirely.

### Step 4 — Build the config and generate

Write a JSON config file (e.g. `/tmp/soatool_config.json`), then run the processor.

### Pre-flight / pre-vetting — ALWAYS run this first for "run soatool on [client]"

Before generating, run the pre-flight gate so the paraplanner decides the ambiguous
inputs and sanitises the data up front (rather than editing the output afterwards):

```bash
python3 soatool.py --preflight "/absolute/path/to/<ClientFolder>"
```

**Hard refuse (2026-09-01, exit code 2):** if insurance is in scope for this client
(KYC `scope.insurance` isn't `"out"`) and no inscalc results JSON (`*_inscalc.json`)
exists anywhere in the client folder, preflight refuses outright — it prints a
`refuse_reason` (in the JSON report and on stderr as `REFUSED: ...`) and exits 2
instead of the normal report. Run inscalc for the client first. This catches a
skipped inscalc run right here, at the gate, instead of letting it reach generation
undetected and only surface much later as `soa-compliance-check`'s B4 "cannot verify
sums insured" FLAG (see that skill's SKILL.md). An insurance-scoped-out client has no
recommendation section to verify, so this refusal doesn't apply to them.

Otherwise it prints JSON. Start with **`ready_to_generate`** (bool) and **`summary`**
— the go/no-go. Then:
- **`resolved`** — what soatool will use (client, platform, model, risk profile, balance,
  scope, full/partial rollover, and the inscalc `assessed_needs` Life/TPD/IP/Trauma).
  Show this to the paraplanner to confirm. Also includes:
  - **`debts_on_record`** — every non-zero debt the Fact Finder itself records (mortgage,
    investment property loan, personal loans).
  - **`liquid_savings`** — all three sources on record where found: `fact_finder_cell`
    (often the non-numeric "Yes" quirk), `kyc_stated` (parsed from the KYC narrative),
    `sme_override` (a manual entry on the calculator's own Insurance Inputs sheet, which
    wins if present), plus `used_by_calculator` and `source`.
  - **`entities`** — the structured entity model (`newsoatool/entity_model.py`):
    `super_funds` (each with its own `cover` list — group cover held INSIDE the fund,
    `structure: "group"`) and `standalone_policies` (one entry per cover type per policy
    from a standalone insurer's own cover summary document, if one was found — see
    `read_existing_cover_summary()`). `super_fund`, `insurer`, `policy_owner` and
    `premium_funding_method` are always separate fields, never concatenated — `policy_owner`
    is a best-effort classification derived from `premium_funding_method` (kept alongside
    it, not replacing it).
- **`flags`** — the same conflicts/mismatches as `data_issues`, in a stable structured shape
  for a later template-fill step to render as adviser flags in the draft:
  `{id, severity, message, source_values, chosen_value}`. Currently emitted:
  `liquid_savings_conflict` (KYC-stated vs. SME/paraplanner-override figures disagree —
  `chosen_value` is what the calculator actually used), `dependant_count_mismatch` (the Fact
  Finder's own dependant list vs. the needs calculator's `children_ages`), and
  `debt_mismatch` / `investment_property_debt_unverified` (see below). `severity` is
  currently always `"warn"` — none of these block generation outright, they require the
  paraplanner to see and confirm the figure in the draft.
- **`decisions`** — questions that need the paraplanner's judgement, each with `options`
  and a `suggested` value + `why`. Present these (e.g. the insurance **scenario** 1–7, the
  **High Growth vs High Conviction** model, whether to supply the **OMNILife quote + OFA
  adviser fee**). Ask the paraplanner; do not guess when `suggested` is null.
  For a **holistic client** (the KYC note has a "Holistic Advice" section) there is also a
  `holistic_sections` decision listing the in-scope modules (cash flow, property, tax,
  education…): newsoatool does not write those sections, so they are added by hand.
  When a holistic client (holistic KYC sections, or a client-docs `facts.json`) wants estate
  planning beyond super nominations and the will and Wider estate planning is not in scope,
  there is an `estate_beyond_scope` **decision** (with the client's `quotes` and
  `gather_if_widened`; refer / widen and hold / record as out of scope; no suggestion, so ask
  the adviser) and a matching WARN flag, shown as an orange note at the SOA's death benefit
  nomination wording. Circumstances alone (trusts or companies they control) give the flag
  without the decision. The SOA keeps estate to nominations and the will either way.
  A couple has one KYC note each in the same folder: pass each person's note explicitly
  (`kyc_note` in the config), because discovery takes the first match.
- **`data_issues`** — data-quality problems the paraplanner must fix in the Fact Finder /
  KYC first (missing balance/income, scope conflicts, missing beneficiary, placeholder data).
  If inscalc's Step 1 has landed an inputs snapshot into `<ClientFolder>/Brightly/<Client
  Full Name>_ff_inputs.json` (always written now — see the inscalc SKILL.md), preflight
  reconciles every FF-recorded debt against it and only raises a `data_issue` on an actual
  mismatch (`debt_mismatch`) — otherwise the debt is verified end-to-end, silently. Without
  that snapshot (inscalc hasn't run yet for this client), a non-zero investment property
  loan raises `investment_property_debt_unverified` asking the paraplanner to check
  manually — re-run preflight after Step 1 to verify it automatically instead.
- **`additional_documents`** + **`helpful_data`** — other documents found anywhere in the
  client folder and what each is good for. **Read the relevant ones to fill gaps** before
  generating. In particular **super/fund statements and screenshots/images are regular,
  primary inputs — always read them**: they carry the current fund's investment option,
  balance, insurance and ICR (current-side fee comparison + holdings) that the Fact Finder
  may not fully capture. Also read Morningstar (current ICR/holdings), ProductRex
  (features/s947D), any OMNILife quote (recommended insurer/premiums — a NEW policy), and
  any existing cover summary (`read_existing_cover_summary()` — a standalone insurer's
  EXISTING policies, feeds `resolved.entities.standalone_policies`).
  The **ongoing adviser fee is the Brightday standard (1.1% p.a., capped $10k)** unless the
  paraplanner specifies otherwise — do **not** look for an OFA: the OFA is *generated with*
  the SOA (an output), so it won't exist yet for new business.

**Workflow:** run `--preflight` → resolve any `data_issues` with the paraplanner → read the
`additional_documents` that fill gaps (super statement, OFA, Morningstar…) → ask the
`decisions` → then run generation with the confirmed `scenario`, `model`, `platform`,
`acclaim`, and (if provided) `fee_scenario` in the config. Only proceed to generate once
the decisions are answered and the data issues are cleared.

**Post-generation compliance vet (automated):** after generating, run the
`soa-compliance-check` (qacheck) skill on the output SOA (with the KYC + Fact Finder) as a
final automated pre-lodgement check, in addition to soatool's own Step 5 AI review. Report
its findings to the paraplanner. This closes the loop — the same tool the compliance team
uses is run before the document ever leaves the paraplanner.

### Master template — one-instruction mode ("run soatool on [client]")

The master template (`Master_SOA_Template.docx`) replaces the 12+ per-platform Word
templates: one file that soatool tailors per client. It supports a **client-folder mode**
so the whole config can be discovered:

```json
{
  "client_folder": "/absolute/path/to/Client Folders/New Business Clients/<Name>",
  "soa_template":  "/absolute/path/to/Master_SOA_Template.docx",
  "scenario":      "1"
}
```

With `client_folder` set, soatool auto-discovers the Fact Finder, KYC note, inscalc output
and insurance quote, and reads the KYC to derive `platform` (the Pearl family), `model`
(risk profile), `risk_profile`, `acclaim`, and the insurance/salary-sacrifice scope. You
still supply/confirm:
- **`scenario`** (1–7) — a judgement call; provide it if the KYC didn't state one.
- **`model`** — override only for **High Conviction** (KYC gives the risk profile, which is
  High Growth; set `"model": "High Conviction"` when that model was recommended).
- **`fee_scenario`** — path to a fee-comparison scenario JSON (see below) to auto-fill the
  fee/product table and the DASH cost narrative. Assemble it from the client's current
  products (Fact Finder) + the recommended DASH + Pearl model + the **OFA adviser fee**.

New master-template config keys:
- `platform` — `"Pearl Lite"` / `"Pearl X"` / `"Pearl Plus"` (drives MDA toggle + naming).
- `model` — the recommended Pearl model (Balanced / Growth / High Growth / High Conviction).
- `performance_fee_start` — overrides the sentence that ends the Pearl Performance Fee insert (default: "Pearl has advised that the
  performance fee applies from no later than 1 October 2026."); set it once Pearl confirms the actual start date.

**Pearl Performance Fee insert.** Every SOA for a Pearl model (Pearl Lite, X or Plus, MDA or not) carries a one-page "Pearl Performance
Fee" insert straight after the Pearl fact sheet: when the fee is charged, how it is calculated (20% of the lesser of the dollar
outperformance and the dollar gain over the high water mark), when it is paid, and a worked example. It names the recommended model
(`{{PlatformName}}`) and the benchmark for the client's risk profile, from the Pearl IPS: Conservative, Balanced, Growth and High Growth
use the matching S&P Blended Equity and Bond index, Moderate uses the Balanced index and High Conviction uses the High Growth index
(`shared/risk_profiles.performance_fee_profile`). A profile Pearl has no benchmark for gives a red adviser prompt, not a guess. The
block is `{{DeleteIfNoPearlPerformanceFee}}`: kept for Pearl platforms (and a blank platform), dropped for a named non-Pearl platform.
Wording (draft, pending owner approval) is in `shared/pearl_performance_fee.json`; `newsoatool/tools/apply_performance_fee_insert.py`
puts it in the template (idempotent). Do not hand-add the insert to a draft.
- `allocation_xlsx` — override the bundled allocation spreadsheet (else the bundled copy).
- `fee_scenario` — fee-comparison scenario JSON; runs the fee calc before generation to
  set `dash_costs_more` and **populate the `{{PlatformProductTable}}` and `{{PlatformFeeTable}}`
  cost tables in the SOA**. **Pass this whenever you can** — it's the reliable path and the
  only way to set a verified `investments`/ICR for the current fund. Without it, an
  auto-derive fallback tries to resolve `{{CurrentSuperFunds}}` (from the Fact Finder) against
  a real `platform_fees.json` product — e.g. "REST" → `rest_super_accum`, using that fund's
  actual verified admin fee and ICR — and only if it **can't** confidently match a known
  fund does it leave the tables for manual adviser completion (never a guessed admin fee).
  Set `current_icr` in config to override the matched fund's default ICR with a
  client-specific one you've verified (e.g. from a super statement). For a **partial
  rollover** (scenarios 1/2/3/6/7 — insurance retained), the auto-derive path
  automatically retains the same balance the holdings table leaves behind ($10k floor)
  in the current fund and includes that fund's ongoing fees in the recommended column,
  so the fee table and holdings table reconcile. A hand-built `fee_scenario` can do the
  same with a top-level `"partial_rollover"` block (see the fee skill's scenario schema).
- `dash_costs_more` — `true`/`false` manual override (normally derived from `fee_scenario`).
- `acclaim` — `true` if the client is from the Acclaim purchased book (else from the KYC).
- `current_option` / `current_5yr_return` — the current fund's investment option and its
  5-year annualised net return, **as read from a super statement or screenshot**; they flow
  into the current-fund row of the performance table (left red for the adviser if omitted).
- `ff_overrides` — list of `[ff_row, ff_col, value]` corrections applied to the Fact
  Finder cells **at read time** (1-indexed FF-sheet coords; col 2 = column B), so BOTH
  the `{{code}}` data and the derived conditionals (has_spouse, has_mortgage, …)
  recompute from the corrected values. Use ONLY to fix **confirmed** data-entry errors
  (e.g. marital status recorded "Single" despite a spouse; a mortgage typed in the wrong
  column), never to invent data. Common cells: `[45,2]` Marital Status, `[73,2]` primary
  residence value, `[74,2]` primary residence debt, `[15,2]` DOB.
- `data_overrides` — dict of `{{code}}: value` applied to the data map **after** the FF
  read — for pure text substitutions with no conditional dependency, e.g. insurer figures
  taken from a non-OMNILife quote (`{{RecommendedInsurer}}`, `{{r1}}`–`{{r3}}`, `{{p1}}`,
  `{{p2}}`, `{{waitingperiod}}`, `{{benefitperiod}}`). Keys may be given with or without
  the `{{ }}` braces. Applied last, just before the template fill.
- **Making a correction stick across re-runs and the pre-flight:** record it in the client's
  `Brightly/overrides.json` instead of (or as well as) the config, with field
  `"ff:<row>,<col>"` (e.g. `{"field": "ff:73,2", "value": 1200000, "who": "…", "date": "…",
  "reason": "…"}`) or `"data:<Code>"`. Every generation run and `--preflight` read them; the
  config's `ff_overrides` / `data_overrides` win over the file for that run. Each applied
  override is logged as `[ff_override] …` / `[data_override] …` on stderr, and the pre-flight
  lists them under `resolved.ff_overrides_applied`. (Implemented 2026-11-16; before that
  both keys were silently ignored.) Dependants: rows `[52,2]` (Yes/No), `[55,2]` (reason) and
  `[56,2]`, `[56,4]`, `[56,6]`… (one age per column); retirement age `[8,2]` / `[9,2]`.
  In a couple's folder, add `"person": "<name>"` to an overrides.json entry so it applies to
  that partner only; entries without `person` apply to both.
- `person` — for a client folder holding **a couple's** Fact Finders / KYC notes: whose files
  to use (full name or a unique first name). The same person's inscalc results and insurance
  quote are picked too (by first name in the file name). Without it, a folder with more than
  one person's files is **not** guessed: the pre-flight stops with a `person` decision (one
  option per person, plus `joint` for two) and generation exits with an error. Pre-flight:
  `--preflight "<folder>" --person "<name>"`. An explicit `fact_finder` path also settles it.
- `joint: true` (+ optional `people`) — **one SOA for both partners** (see
  `JOINT_SOA_PLAN.md`). Each partner's SOA and OFA is generated by the normal pipeline into
  `Brightly/joint_parts/<Person>/`, then combined into
  `SOA_Draft_Joint_<A>_and_<B>_<date>.docx`. Household sections (listed in
  `joint_sections.json` as `shared`) appear once; personal advice (`per_person`) appears for
  each partner under a label that is just their name. No template wording is added or
  changed. ⚑ Brightly Review notes mark the cover (confirm both names), any shared section
  where the partners' drafts differ, and any section missing from the map. Each partner's OFA
  is copied to `Brightly/` unchanged. `people` is a list of per-person config overrides,
  e.g. `[{"person": "A", "fee_scenario": …}, {"person": "B", …}]`; top-level keys are
  household defaults. Run the AI review pass and qacheck on the **parts** in `joint_parts/`
  (the figures come from them), then rebuild the joint draft. Refresh the table of contents
  in Word (F9) before sending.
- `factsheets_dir` — folder of the current Pearl fact-sheet PDFs (SharePoint →
  `Admin ( Do Not Touch )/Templates/Pearl Factsheets`). Used to swap the correct model's
  fact-sheet image into the SOA (see below). Falls back to the standard synced path; if the
  fact sheet can't be found the image is left unchanged and the run reports it.

Every generated SOA has its Word comments stripped and the platform PDS/TMD tables and
risk allocation table generated automatically.

**Model-specific assets (chart + fact sheet).** The master template was built from a
*Balanced* example, so two decorative images are model-specific: the "Your Risk Profile vs
Recommendation" **allocation bar chart** and the full-page **Pearl fact sheet**. `soatool`
now regenerates both for the recommended `(platform, model)` and swaps them into the SOA:
the bar chart is drawn from the SAME allocation spreadsheet as the `{{RiskAllocationTable}}`
(so they always agree), and the fact sheet is rendered from the current Pearl fact-sheet PDF
resolved via `factsheets_dir` (Pearl X → *Pearl X (DAA)*, Pearl Lite → *Pearl X (SAA)*,
Pearl Plus → *Pearl Plus*; these filename labels are for the lookup only). The generation log prints `Model assets: chart=…; factsheet=…`.
Requires `matplotlib` + `PyMuPDF` (in requirements.txt); if unavailable the images are left
as-is. **Always confirm the log shows the swap succeeded** — a "skip" means the SOA still
shows the Balanced chart/fact sheet and the adviser must replace them manually. If the log
reads `factsheet=skip: fact sheet is cloud-only (OneDrive sync pending)`, the PDF exists but
its bytes weren't local — pin the Pearl Factsheets folder (see one-time setup above) or open
the PDF once to force a download, then re-run; do **not** report the fact sheet as missing.

**Config format (full / explicit):**

```json
{
  "fact_finder":    "/absolute/path/to/FactFinder.xlsx",
  "soa_template":   "/absolute/path/to/Master_SOA_Template.docx",
  "kyc_note":       "/absolute/path/to/KYC_FileNote.docx",
  "ofa_template":   "/absolute/path/to/OFA_Template.docx",   // optional — defaults to the bundled OFA
  "platform":       "Pearl Plus",
  "model":          "High Growth",
  "risk_profile":   "High Growth",
  "scenario":       "2",
  "rollover_type":  "Full",
  "no_insurance":   false,
  "no_trauma":      false,
  "no_tpd":         false,
  "no_salsac":      false,
  "insurance_only": false,
  "investment_switch": false,
  "current_portfolio": "",
  "sg_destination": "",
  "goals": {
    "super":            "Client wants to consolidate super into one fund.",
    "insurance":        "",
    "salary_sacrifice": "Client wants to maximise concessional contributions.",
    "estate_planning":  "",
    "retirement":       "Client aims to retire at 65 with $1.2M in super."
  },
  "output_dir": "/absolute/path/to/output/folder",
  "inscalc_output": "/absolute/path/to/client_inscalc.json",
  "brightly_suggestions": "/tmp/brightly_suggestions.json"
}
```

Omit `kyc_note`, `inscalc_output`, or `brightly_suggestions` keys if those files are not provided. The `ofa_template` key is also optional: when omitted, the skill uses its **bundled** `Ongoing Fee Agreement and Consent Form BDA.docx` so an OFA is always generated alongside the SOA. Supply `ofa_template` only to override with a different template. If `output_dir` is omitted, output is saved to the same folder as the Fact Finder.

### Advice blocks, further service and the ROA (shared wording)

The SOA template carries wording that is shared with the ROA templates and checked by `soa-compliance-check` (check `E1`).
The wording lives in **`shared/advice_blocks.json`**; after editing it run `python newsoatool/tools/apply_advice_blocks.py`
to rebuild `Master_SOA_Template.docx` (it is idempotent; `--check` reports without writing) and, for the ROA,
`python newsoatool/tools/build_roa_template.py`. **Draft wording: compliance to approve before deployment.**

Optional config keys (all have defaults):

| Key | Default | Effect |
|---|---|---|
| `advice_currency_days` | `30` | "This advice is current for N days" in Disclaimers (30 vs 90 pending the licensee decision) |
| `licensee_name` | `Banyan Securities Pty Ltd` | Approved-products line and the privacy consent |
| `further_service` | `ongoing` | `ongoing`, `fixed_term` or `none`: which "Further Advice and Service" variant is kept |
| `fixed_term_months` | blank | Term shown for `fixed_term` (an adviser-fill marker appears if blank) |

**Record of Advice (No Change / Review - No Change):** `newsoatool/ROA_No_Change_Template.docx` is filled by
`python newsoatool/roa_fill.py inputs.json output.docx` (see `roa_inputs.example.json`, fictional). `"review": true` keeps the
goals-progress section and fills its table from `goals`; `circumstances_changed` / `costs_changed` switch the wording.
Anything not supplied stays as a visible `{{Code}}` and is listed when the script finishes.

### Investment-switch mode (intra-platform)

Set `"investment_switch": true` when the client is **already on the recommended platform**
(e.g. DASH Super Simplifier) and only the investment/sleeve changes — e.g. switching from
**Pearl Plus High Growth to Pearl X High Growth within DASH**. This removes the rollover
recommendation, the platform feature comparison, and the "Alternative Platforms Considered"
section, and frames the advice as a switch rather than a platform move. Set
`"current_portfolio"` to the sleeve being switched **from** (e.g. `"Pearl Plus High Growth"`),
and make the `fee_scenario` compare the current sleeve vs the new sleeve on the **same**
platform. Leave `investment_switch` false (default) for a normal platform-transition SOA.
Note: the client's Fact Finder should reflect their current on-platform position; if it still
shows the pre-transition fund, the "Your Current Super" section will read from that.

**Standard output location:** Always set `output_dir` to a `Brightly` subfolder under the client's folder. Example:
`/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/New Business Clients/<ClientName>/Brightly`

⚠️ **OneDrive deadlock on a file this skill just wrote:** if anything afterwards
(copying the generated SOA/OFA/Fee Comparison `.docx` somewhere else, reading it
back for a review pass, attaching it to a Teams message) hits `OSError: [Errno
11] Resource deadlock avoided` on a path this run just produced, that is the
SAME OneDrive File Provider deadlock documented in kycnote/SKILL.md — the
provider hasn't finished settling from the write yet, not a real failure.
**Do not give up on the first attempt and fall back to `[FLAG]`/manual-fill.**
Retry with the same nudge: `open "<the file's containing folder>"` (forces the
provider to materialise it), wait ~5 seconds, then retry the copy/read. Retry a
few times before concluding the file is genuinely stuck — a fresh write settling
can take longer than a single 5-second wait.

**Run the processor:**

```bash
python3 soatool.py --config /tmp/soatool_config.json
```

Run with `workdir` set to this skill's directory.

The processor prints progress lines followed by two OUTPUT lines (no zip) — the SOA
and, because the OFA template is bundled and used by default, the OFA:
```
OUTPUT: /path/to/Brightly/SOA_Draft_ClientName_YYYYMMDD.docx
OUTPUT: /path/to/Brightly/OFA_Draft_ClientName_YYYYMMDD.docx
```
(Only the SOA line is printed if the OFA template has been removed/overridden with a missing path.)

### ⚠️ Hard rules — editing a generated SOA (paraplanner feedback, 2026-11-12)

The template and scenario-library wording is approved, standard Brightday wording. Your job is
to fill it in correctly, **not to improve, personalise or re-explain it.** A paraplanner lost
time re-checking an SOA because an agent rewrote several standard paragraphs in one day.

1. **Never reword template or library wording.** No paraphrasing, "tightening",
   personalising or restating. These two are named because they were rewritten:
   - "The time between your current age ({{CurrentAge}}) and retirement ({{RetirementAge}}) is
     reasonably significant." — keep it exactly; only the two codes are filled.
   - "Other Insurance Strategies Considered" — "We considered implementing the recommended
     insurance cover with another insurance provider, however, as you can see below
     {{RecommendedInsurer}} is cheaper than the two listed insurers…" — keep it exactly.
2. **A wording problem is annotated, not fixed.** If a sentence is wrong for this client, add a
   Step 5 suggestion (⚑ Brightly Review note); don't rewrite it.
3. **Change text only when the paraplanner asks for that specific change** in this
   conversation. Change only that, mark it in blue, and log it in Step 5.6.
4. **Never choose the recommended insurer.** With no "recommended" marker, soatool uses the
   **cheapest** insurer (premium after rebate) and prints `RECOMMENDED INSURER = CHEAPEST`.
   Tell the paraplanner which one that is. Write `recommended_insurer` in `overrides.json`
   **only** when the paraplanner or adviser names the insurer. Feature scores never decide it.
   If the chosen insurer isn't the cheapest, soatool annotates the "…is cheaper than…" paragraph
   for the adviser's reason; leave that note for the adviser.
5. **Never write words for the client.** No quotation, opinion or reason attributed to the
   client unless it's verbatim in the KYC, Fact Finder or call transcript.

### Step 5 — AI Review Pass

After the SOA is generated, run a factual consistency review. This is **always performed** unless the user explicitly says to skip it.

#### 5a — Extract the SOA paragraphs

```bash
python3 soatool.py --extract-text "/absolute/path/to/SOA_Draft.docx"
```

This prints a JSON array of every non-empty body paragraph, e.g.:
```json
[
  {"index": 12, "text": "Protecting your family and children...", "style": "Normal"},
  ...
]
```

#### 5b — Review for factual contradictions

Read the paragraph list alongside the `REVIEW_CONTEXT` facts printed by Step 4.

**Your task:** Identify paragraphs that contain an obvious factual contradiction with the client's actual situation. Flag only things a paraplanner would immediately agree are wrong for this client. When in doubt — do not flag.

**Conservative rules — only flag when ALL of these apply:**
- The paragraph makes a specific, concrete claim about the client's life situation
- The client fact directly contradicts it (e.g. paragraph says "your children" but `has_children = No`)
- It is not aspirational, hypothetical, or general financial language
- It is not a heading, table heading, or legal boilerplate
- You are confident the flag adds value — not noise

**Common factual contradictions to look for:**

| Client fact | Paragraph language that may not apply |
|---|---|
| `has_children = No` AND `has_spouse_or_partner = No` | "your family", "your children", "your dependants", "protecting those who depend on you" |
| `has_children = No` (but has spouse) | "your children", "your kids", references to child-specific expenses |
| `owns_primary_residence = No` | "your home", "your mortgage", "your property", "home loan repayments" |
| `has_mortgage = No` | "your mortgage repayments", "your home loan" |
| `has_any_debt = No` | "your debts", "debt repayment", "outstanding liabilities" |
| `has_spouse_or_partner = No` | "your partner", "your spouse", "as a couple", "joint income" |
| `has_current_super_insurance = No` | "your existing cover", "your current insurance policy" |
| `salary_sacrifice_scoped_in = No` | salary sacrifice strategy paragraphs, personal contribution strategy paragraphs |
| `insurance_advice_scoped_in = No` | insurance recommendation paragraphs |

**⚠️ Hard rule for salary sacrifice:** If `no_salsac = true` (i.e. salary sacrifice was out of scope per the KYC note), flag **any** paragraph that discusses salary sacrifice, personal contributions, concessional contribution strategies, or pre-tax super contributions as a factual contradiction. These sections must not appear in the SOA.

**Maximum 8 suggestions per document.** If there are more than 8 potential flags, prioritise the most obvious ones.

**Do not flag:**
- Headings or sub-headings
- General advice statements that could apply to any client
- Goals sections or aspirational language
- Legal disclaimers or regulatory boilerplate
- Anything you are not confident about

#### 5c — Write the suggestions file

Write a JSON file at `/tmp/soatool_suggestions.json`:

```json
[
  {
    "search_text": "exact verbatim phrase from the paragraph (minimum 6 words)",
    "reason": "Plain-English reason for the flag — written for the paraplanner, e.g. 'Client has no children — this paragraph refers to protecting your children'"
  }
]
```

Rules for `search_text`:
- Must be a verbatim extract from the paragraph (will be searched case-insensitively)
- Use at least 6 words so it uniquely identifies the paragraph
- Do not include punctuation at boundaries if it could cause a mismatch

If you find **no contradictions**, write an empty array `[]` and skip Step 5d.

#### 5d — Apply the suggestions

```bash
python3 soatool.py --apply-review "/absolute/path/to/SOA_Draft.docx" \
  --suggestions /tmp/soatool_suggestions.json
```

This overwrites the SOA file in place. The output prints:
```
REVIEW_APPLIED: 3 suggestion(s) annotated → /path/to/SOA_Draft.docx
```

Each flagged paragraph in the document will be highlighted in yellow with an orange **⚑ Brightly Review:** note immediately above it explaining the reason. The paraplanner reads the note, decides whether to delete the paragraph, and removes the note when done.

---

### Step 5.5 — Auto-run the fee & product comparison

Once the SOA (and OFA) have been generated, **automatically run the `client-fee-comparison` skill** to produce the Fee & Features comparison for this client. Do not ask for permission — this is a standard part of the SOA workflow (a s947D replacement analysis needs the cost comparison and the features/benefits comparison alongside the advice).

Invoke it exactly as if the user had said "run fee skill on [Client Full Name]", but **skip its Step 0 discovery** and pass what you already have directly:

- **Client name** and the output `Brightly\` folder (same folder as the SOA).
- **Current products / balances / investments** — from the Fact Finder you already read. Pass the Fund Type cell (row 91, "Fund Type (Accumulation/Defined Benefit)") through as each account's `account_type` — the fee skill excludes anything that isn't Accumulation (Defined Benefit, Insurance Only, etc.) from the comparison automatically, so don't filter it out yourself first; just pass it through.
- **Reuse the current fund's already-resolved product key.** The SOA generation's own `REVIEW_CONTEXT` line (printed at the end of Step 4/5) carries `resolved_current_product: {"product_key": ..., "fund_name": ...}` whenever the in-SOA fee table successfully matched the fund to a real, verified `platform_fees.json` entry. If it's non-null, use that **exact** `product_key` as the account's `product` in the fee-comparison scenario — do not re-identify the fund yourself from the Fact Finder. This keeps the standalone Fee Comparison numbers identical to the in-SOA table (one resolution, not two independent guesses that could disagree), and — since `platform_features.json` is keyed the same way — automatically surfaces any features already banked for that fund with no extra lookup. If `resolved_current_product` is null (no confident match, or an explicit `fee_scenario` was used), fall back to identifying the fund yourself as before.
- **Recommended product** — DASH Super Simplifier + the **Pearl portfolio** being recommended in this SOA. The family comes from the advice/template (Pearl Lite = Pearl X SAA, Pearl X = Pearl X DAA, Pearl Plus — but write only Pearl Lite / Pearl X / Pearl Plus in the SOA) and the risk profile is the one confirmed in Step 3 (e.g. Risk Profile "High Growth" → "Pearl X High Growth"). If the family is ambiguous, ask the adviser.
- **Adviser fee** — the ongoing arrangement from the OFA / config.

The fee skill saves `Fee Comparison - [Client Full Name].docx` and `.xlsx` to the client's `Brightly\` folder.

If it completes, add its output paths to the Step 6 report — **and check whether the
Features & Benefits section flagged the current fund as unbanked** (a bold "⚠ ... is not
yet in the features bank" note). If so, **say this in the Step 6 report too**, not just
leave it in the document — e.g. *"Note: [Fund] isn't yet in the features bank — its
Features & Benefits row are 'Not stated' until someone fetches its PDS/ProductRex (see
client-fee-comparison SKILL.md Step 4b)."* If it fails for any reason (e.g. missing Fact Finder investments, LibreOffice/openpyxl unavailable, recommended portfolio unclear), report the SOA as done and tell the user:

> "SOA draft saved. The fee & product comparison could not be completed automatically — run 'run fee skill on [Client Full Name]' to produce it when ready."

### Step 5.6 — Log the run

Append one entry to the client's shared changelog (`[ClientFolder]/Brightly/changelog.json`
— read by `soa-compliance-check` and shared with every skill in the pipeline; the
`client-fee-comparison` sub-run from Step 5.5 already logs its own entry, so don't
duplicate its flags here). Write a JSON file and append it:

```bash
python3 ~/.openclaw/workspace/skills/newsoatool/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

**Log the run even if generation failed or was incomplete.** Set `status`:
`completed` on a clean draft; `partial` if any `[FLAG]` markers remain; `failed`
if it could not be produced. **Also log the preflight hard-refuse:** when
`--preflight` exits with code 2 (e.g. insurance in scope but no inscalc results),
append a `failed` entry naming the `refuse_reason` in `notes` before surfacing the
refusal — a refused run still happened and must be auditable. (Absolute path
above — no longer depends on `workdir`.)

Cover, as `flags`:
- Every **Step 3.5 Brightly suggestion** — `severity` per its nature (a data
  inconsistency worth the adviser's attention is `material`; a drafted goal/note is
  `minor`), `resolution: "applied"` with `resolved_by: "paraplanner_instruction"` if
  the paraplanner confirmed/amended it, or `"auto"` if Brightly proceeded with its own
  suggestion unchallenged.
- Every **Step 5 AI review flag** — `severity: "material"` (a factual contradiction
  reaching a client document), `resolution: "deferred"`, `resolved_by: "unresolved"`
  — these are annotated in the document for the paraplanner to actually resolve
  (delete or keep), not fixed by this run.
- If Step 4's fee comparison hard-stopped and was proceeded past with
  `allow_missing_fee_comparison: true` — `severity: "critical"`,
  `resolution: "applied"`, `resolved_by: "paraplanner_instruction"` (it requires
  explicit approval to reach this state — see Step 4).

If none of these applied (no suggestions, no AI-review flags, fee comparison resolved
cleanly), `flags` is `[]`. This runs silently unless it errors — a changelog write
failure should never block the SOA being reported as done.

### Step 6 — Report to the user

Tell the user:
- The full output paths — the SOA, the OFA (generated by default), and the Fee & Features comparison (.docx + .xlsx) from Step 5.5
- Confirm SOA + OFA were both produced (saved as separate files in the `Brightly` folder); note it if the OFA was intentionally skipped
- The compliance reminder below

> **Compliance Notice:** This is a draft SOA only. All auto-populated content is flagged in red and must be reviewed and approved by a licensed financial adviser before the document is issued to any client. Brightday Australia ABN 45 674 252 905.

---

## What gets auto-populated (in red)

Personal details, income, super balances, insurance covers, assets, liabilities, key dates, fee calculations, risk profile, binding death nominees, OFA dates, and inflation-adjusted retirement projections (`{{InflationGrowthTable}}`). Fields without a mapped source remain as raw `{{code}}` text for manual completion.

### Per-fund super table

`{{tbl_CurrentSuperFundsRiskProfilePerformance}}` is replaced with a dynamically built Word table showing **one section per super fund**. Each section shows the fund name (navy header), type, current balance, insurance policy (Yes/No), and — when insurance is present — life, TPD, IP, waiting period, benefit period, and premium rows. Funds with no insurance show "None" for the insurance policy row.

### Rollover fund codes

Two new codes allow scenario paragraphs to distinguish which funds receive a full rollover vs a partial rollover. The determining factor is **whether the fund has active insurance** (Fact Finder row 100). Funds with insurance must retain a balance to keep the insurance opt-in active, so they receive a partial rollover. Funds with no insurance can be fully rolled out.

| Code | Value |
|---|---|
| `{{FullRolloverFunds}}` | Comma-separated names of funds where row 100 = "No" (no insurance — full rollover) |
| `{{PartialRolloverFunds}}` | Comma-separated names of funds where row 100 = "Yes" (has insurance — partial rollover to maintain opt-in) |

Example: if Aware has no insurance and Rest has insurance, then `{{FullRolloverFunds}}` = `Aware` and `{{PartialRolloverFunds}}` = `Rest`.

### OMNILife insurance quote codes

These codes are populated automatically when an OMNILife insurance summary (`.doc` or `.docx`) is found in the client folder. **If no file is found, every code below becomes a red `[FLAG: code_name]` marker — never a raw `{{code}}` placeholder** (see Fill-engine hardening below).

Sums insured (`{{r1}}` Life, `{{r2}}` TPD, `{{r4}}` Trauma) are cross-checked against inscalc's assessed needs (`{{NeedsAnalysisLifeInsurance}}`/`{{NeedsAnalysisTPD}}`/`{{NeedsAnalysisTrauma}}`) once both are in `data`. A gap beyond $5,000 or 5% (whichever is larger) renders an orange adviser-flag paragraph near the needs-analysis section — the paraplanner still reviews the quote, but reviews a filled, cross-checked value instead of an empty code.

`{{CurrentInsurer}}` is a *different* field from this family — it comes from the client's **existing** cover (a standalone insurer's own cover-summary document, `read_existing_cover_summary()` — Workstream 3), never from the OMNILife quote (which is for a **new** recommended policy) and never a template default or hand-typed value.

**Naming pattern — read this first:**

The `p2` family (`{{p2}}`, `{{p2_2}}`, `{{p2_3}}`) are always **premium dollar amounts**. The insurer/product names are always in the `Insurer` family (`{{RecommendedInsurer}}`, `{{altInsurer1}}`, `{{altInsurer2}}`). These two groups are never swapped.

Concrete example with two insurers in the OMNILife comparison:

| Code | Example value | Type |
|---|---|---|
| `{{RecommendedInsurer}}` | `OnePath OneCare` | Product name |
| `{{p2}}` | `$2,251.41` | **Premium** |
| `{{altInsurer1}}` | `Clearview ClearChoice` | Product name |
| `{{p2_2}}` | `$2,294.48` | **Premium** |
| `{{altInsurer2}}` | *(raw placeholder — no 3rd insurer)* | Product name |
| `{{p2_3}}` | *(raw placeholder — no 3rd insurer)* | **Premium** |

Full code reference:

| Code | Description |
|---|---|
| `{{RecommendedInsurer}}` | Recommended — product name |
| `{{r1}}` | Recommended — Life sum insured |
| `{{r2}}` | Recommended — TPD sum insured |
| `{{r3}}` | Recommended — IP monthly benefit |
| `{{r4}}` | Recommended — Trauma sum insured |
| `{{p1}}` | Recommended — Premium before rollover/rebate |
| `{{p2}}` | Recommended — Total premium after rebate (dollar amount) |
| `{{f1}}` | Recommended — Feature score |
| `{{waitingperiod}}` | Recommended — IP waiting period |
| `{{benefitperiod}}` | Recommended — IP benefit period |
| `{{altInsurer1}}` | Alternative 1 — product name |
| `{{r1_2}}` | Alternative 1 — Life sum insured |
| `{{p2_2}}` | Alternative 1 — Total premium after rebate (dollar amount) |
| `{{f2}}` | Alternative 1 — Feature score |
| `{{altInsurer2}}` | Alternative 2 — product name |
| `{{r1_3}}` | Alternative 2 — Life sum insured |
| `{{p2_3}}` | Alternative 2 — Total premium after rebate (dollar amount) |
| `{{f3}}` | Alternative 2 — Feature score |

## What stays raw (for adviser to complete)

Goals (unless provided via KYC note or config), needs analysis figures, salary sacrifice tables, super fund performance tables, and the **alternative**-insurer (position 2/3) OMNILife fields (`{{altInsurer1}}`, `{{r1_2}}`, `{{p2_2}}`, `{{f2}}`, `{{altInsurer2}}`, `{{r1_3}}`, `{{p2_3}}`, `{{f3}}`) when the comparison has fewer than 3 insurers — `remove_unfilled_alt_insurer_rows()` normally deletes the whole feature-comparison row for these first, so they rarely reach this fallback at all. Everything else — including the **recommended**-insurer OMNILife fields (`{{RecommendedInsurer}}`, `{{r1}}`–`{{r4}}`, `{{p1}}`, `{{p2}}`, `{{f1}}`, `{{waitingperiod}}`, `{{benefitperiod}}`) and `{{CurrentInsurer}}` — is replaced with a red `[FLAG: code]` marker when unresolved, instead of silently reaching the draft as raw `{{ }}` text (see Fill-engine hardening below). The recommended-insurer family and `{{CurrentInsurer}}` used to be left raw too, on the theory the paraplanner would fill them by hand — that was the root cause of a real draft (2026-08, client "Lange") shipping with unfilled quote codes and a hand-typed **wrong** current-insurer name. Removed 2026-09-01.

## Conditional sections

The processor automatically removes document sections based on client data (e.g. age, balance, insurance presence) and the section toggles you set. Scenario blocks for scenarios not selected are also removed automatically.

## Required pre-commit check (2026-09-01)

Before committing any change to `soatool.py`, `entity_model.py`, `fee_integration.py`, or
any active template, regenerate the synthetic Whitfield draft and record its counts in the
commit message:

```bash
python3 tests/fixtures/synthetic/generate_synthetic_case.py
python3 tests/test_workstream4b_computed_tables.py    # also prints the counts
```

Or by hand, against `tests/fixtures/synthetic/whitfield/SOA Draft - Marcus Whitfield.docx`:
grep its extracted text for the count of `{{` (unresolved/leftover template codes),
`⚑ ADVISER` **as literal body text** (a template-authoring note that should have rendered
as an orange flag or been resolved — see Fill-engine hardening below; zero is required,
not just recorded), and `[FLAG:` (codes with no resolver at all, per the code registry).
Record all three counts in the commit message. This is a trend check, not (yet) a
zero-tolerance gate — Whitfield's `{{` and `[FLAG:` counts are non-zero by design (no
OMNILife quote fixture exists yet, and several goal/salary-sacrifice fields are
deliberately out of scope) — but a count that goes UP without an explanation in the same
commit message is a regression signal worth stopping on.

## Fill-engine hardening (Workstream 4a, 2026-09-01)

- **Code registry.** Every `{{code}}` across the three active templates (`Master_SOA_Template.docx`, the OFA, `scenario_library.docx`) must resolve to something: a `data` key, `UNMAPPED_CODES`/`ADVISER_RAW_FIELD_CODES` (deliberately raw — as of 2026-09-01 scoped ONLY to the alternative-insurer position 2/3 fields, see "What stays raw" above), `_MARKER_PROMPTS` (a friendly late-stage prompt), a structural marker pattern (`DeleteIf*`/`RowDeleteIf*`/`Scenario*`), or an explicit, commented `KNOWN_DEFERRED_CODES` entry. `tests/test_template_code_registry.py` walks all three templates and fails on any code with none of the above, AND asserts the recommended-insurer/`CurrentInsurer` family is never re-added to the raw-exemption sets — run it after any template or resolver change. At the time of writing it found and fixed two dead-code gaps (`_MARKER_PROMPTS` was defined but never wired up) and documented one genuine, incomplete conditional (`{{DeleteIfNoUnderwrittenCover}}` — a stray marker with no matching `{{End...}}`, deferred pending the paraplanner's wording). `data` is now checked before any exemption set, always — checking exemptions first was a real bug that silently left a *resolved* value (e.g. a real OMNILife quote figure) as its raw `{{code}}` whenever the code also happened to be in an exemption set.
- **`flags.json`.** Any code that still has no resolver at generation time is replaced with a red `[FLAG: code_name]` marker (no braces in the marker text, so it never reintroduces a literal `{{`) and recorded in `<output_dir>/flags.json` (`unresolved_codes`, split by `soa_unresolved_codes`/`ofa_unresolved_codes`).
- **Conditional rule objects.** `CONDITIONAL_RULES` documents `{id, deciding_input, keep, delete, condition_key, instruction_text}` for conditionals whose logic isn't obvious from a comment alone. Only `linked_structure_statement` (→ `DeleteIfTPDNotAboveLife`) is populated — see `TEMPLATE_TODO.md` for the rest (trauma employed/unemployed, an orphaned `{{DeleteIfNoUnderwrittenCover}}`, and a discrepancy: no "premium frequency" or "rollover vs new policy" prose was found anywhere in the templates). `strip_internal_instruction_notes` silently strips a `"⚑ ADVISER:"` line ONLY when its exact text matches a `CONDITIONAL_RULES` entry's `instruction_text` (i.e. it's genuinely resolved by a real conditional now) — any OTHER `"⚑ ADVISER:"` line is rewritten in place as a visible orange adviser-flag paragraph instead, so an open template-authoring gap is never silently invisible in the draft. See `TEMPLATE_TODO.md` for the full list and the process for closing each one.
- **`merge_runs()` / `normalize_match_text()`.** `process_paragraph_text` now merges adjacent identically-formatted runs before matching (a `{{code}}` split across several runs — a common Word artifact — is otherwise invisible to the matcher). Anchor/search-text matching (`apply_ai_review_suggestions`, `apply_preflight_flags`) normalises NBSP → space and curly quotes → straight quotes before comparing — real template prose routinely has both (e.g. "dependants'" renders with a curly apostrophe on disk).
- **Red font exception.** Every substituted/flagged run is still FF0000, **except** inside a cell whose run colour is already explicitly `FFFFFF` (a deliberately styled white-on-dark design element) — turning that red would reduce legibility and misrepresent a styling choice as an auto-populated field.
- **WS3 preflight flags rendered in-draft.** `apply_preflight_flags(docx_bytes, flags)` takes `report["flags"]` (from `soatool.preflight_client()`) and inserts an orange (`C05000`) adviser-note paragraph at the relevant section, keyed by each flag's `id` via `FLAG_LOCATION_ANCHORS`. Wired into `main()`: pass the preflight report's `flags` list through the generation config's `"preflight_flags"` key. Searches table cells as well as body paragraphs (an anchor like "No. of Dependent Children:" lives in a cell, not a body paragraph — `doc.paragraphs` alone would never find it).
- **Dependant-age dual-source reader.** `read_fact_finder()` previously read child ages only from the numeric "Fact Finder" sheet's row 56. A real Fact Finder can use the "Type Here" wide-row convention exclusively (or the two can disagree) — reading only row 56 silently returned **zero** dependants in that case, which is what produced an incorrect dependant count on a real client. Both sources are now read; the numeric sheet wins when present, otherwise Type Here is used, and a `dependant_age_source_mismatch` preflight flag fires only when **both** sources have data and it disagrees (one source being empty is the normal case, not a disagreement). See `tests/test_dependant_age_dual_source.py`.

## Computed tables (Workstream 4b, 2026-09-01)

- **Commission.** `fill_insurance_commissions(doc, rates)` computes `commission = rate x premium, then licensee split` — `rates` (a dict with `upfront_rate`/`ongoing_rate`/`licensee_split`) comes from config via `data["_commission_rates"]` (config keys `commission_upfront_rate`/`commission_ongoing_rate`/`commission_licensee_split`), defaulting to the Brightday standard (`DEFAULT_COMMISSION_RATES`: 66%/22% of premium, 10%/90% Licensee/Brightday). The premium itself always comes from the OMNILife quote parser (whatever `read_omnilife_quote()` already populated the row's Premium cell with) — this function only computes the split, never the premium.
- **Fee comparison.** The Current-vs-Recommended product table and the platform fee-recipient breakdown (`fee_integration.py`'s `insert_product_table`/`insert_platform_fee_table`) were already generated from the fee workbook's calculated result, in the template's own table style — pre-existing, not new in 4b. New: `insert_platform_cost_sentence(doc, current_total, recommended_total)` inserts a dynamic, red, generated sentence with the actual $ figures ("...estimated at $X p.a., compared to $Y p.a...."), right after whichever DASH-cost boilerplate note survived conditional deletion (`DeleteIfDashCostsMore`/`DeleteIfDashCheaper` — pre-existing; these already correctly remove the "more cost-effective" boilerplate when the total cost is higher, gated on `dash_costs_more`). Must run AFTER `apply_conditional_deletions`, since it anchors on whichever boilerplate note's text actually survived.
- **OFA.** Generated through the same `process_soa()` engine as the SOA, from the same `data` dict (`{{zzz}}` annual / `{{zzzMonthly}}` monthly ongoing-fee codes, computed once in `read_fact_finder()` from the Fact Finder's own super balance — 1.1% p.a., capped $10,000) — so the SOA and OFA figures reconcile by construction, not by a separate check. `tests/fixtures/synthetic/build_soa_and_ofa.py` builds both for the Whitfield case; `tests/test_workstream4b_computed_tables.py` asserts the SOA's ongoing-fee figure equals the OFA's annual figure, and the OFA's monthly figure equals annual/12.

## No raw codes, ever (2026-09-01 correction)

`UNMAPPED_CODES` is now permanently **empty** — every code that used to be exempted (goals, salary-sacrifice fields, the whole needs-analysis-table family) now resolves from real data (goals: KYC-note narrative, merged via `_run_generate()`'s existing `goal_overrides` logic) or becomes a red `[FLAG: code_name]` marker, same as everything else. `tests/test_template_code_registry.py` fails if `UNMAPPED_CODES` is ever non-empty again. The OMNILife recommended-insurer family also lost its exemption (see the earlier "Scope correction" entry) — between the two, essentially nothing is allowed to stay raw or silently unresolved.

A second placeholder class was added alongside `{{code}}`: `BRACKET_RESOLVERS` matches bracket-style prose the template author left for someone to fill in by hand (regex `\[[^\]]{4,}\]`, containing "adviser"/"insert"/a slash-separated option list) and resolves it where the input is known — currently just `"[Monthly/ Quarterly/Six Monthly/Annually] upon renewal"` (premium frequency), resolved from `data["_policy_funding_methods"]` (a rollover-funded existing policy → `"Annually"`) — else renders `[FLAG: ...]`, exactly like an unresolved code. `TEMPLATE_TODO.md` tracks candidates not yet resolvable. Every inline "[adviser to insert ...]" default string in the codebase (`{{Beneficiary}}`, `{{ClientQuote}}`, the fee-table safety net) was also converted to `[FLAG: CodeName]` — one uniform marker convention, not two.

The Whitfield fixture (`tests/fixtures/synthetic/build_soa_and_ofa.py`, now driving `_run_generate()` directly — the real, full pipeline, not a partial hand-rolled reimplementation) hits the pre-commit target: `{{` = 0, brackets = 0, `[FLAG:` under 10. See `tests/fixtures/synthetic/README.md`.

## Feature bank hardening (Workstream 4c, 2026-09-01)

The Features & Benefits comparison (client-fee-comparison's `features_layout.py`,
Step 5.5) already had a working features bank, per-row citations, and a rendered source
line — this workstream closed two remaining gaps:
- **Hard flag on a genuinely missing product.** A whole unbanked product used to render
  every row with the same soft `"Not stated — confirm against PDS"` text as a single
  missing row on an otherwise-banked platform — indistinguishable. Now a whole missing
  product renders every cell as a hard `[FLAG: ... features unavailable ...]` marker
  (`features_layout._unbanked_flag`); a single missing row on a banked platform still
  reads the softer "Not stated". Fetch the PDS and `manage_features_bank.py
  set-platform` it — never a template default.
- **`"Not applicable (member-direct fund)"`** for Adviser Tools rows on a fund with no
  adviser servicing at all (`"member_direct": true` on the bank entry, or
  `current_member_direct`/`recommended_member_direct` in a scenario's `features`
  override) — a stronger, different claim from "not stated": the feature genuinely
  doesn't exist for this fund, not merely unchecked.

See `client-fee-comparison/references/features-taxonomy.md` and
`tests/test_workstream4c_feature_bank.py`.
