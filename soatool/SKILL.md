---
name: soatool
description: >
  LEGACY per-template SOA / OFA generator for Brightday Australia (the older matrix of
  per-platform/per-profile Word templates). The current, default SOA generator is
  **newsoatool** (single master template) — prefer it for any ordinary "draft the SOA"
  request. Only use **soatool** when the user explicitly names it ("run soatool", "use the
  old/legacy soatool", "the per-template SOA tool") or explicitly asks for the legacy
  matrix-template engine. It reads a client Fact Finder spreadsheet and populates a Word
  template; OFA may also be referred to as "ongoing fee arrangement", "ongoing services
  agreement", or "ongoing fee agreement" — all the same document. All auto-populated
  content is inserted in red font for mandatory adviser review.
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
---

# SOA Tool — Brightday Australia

> **Advice documents are Calibri.** Every SOA and ROA is set entirely in Calibri, including any part you write or edit by hand. The scripts enforce it on save (`shared/house_font.py`). The OFA and other non-advice documents keep their own fonts.

> **Legacy skill.** `newsoatool` (single master template) is the current default SOA/OFA
> generator. Use **soatool** only when the user explicitly asks for it by name or for the
> legacy per-template engine — a plain "draft the SOA for X" should route to `newsoatool`.

Use this skill when the user **explicitly** asks for the legacy per-template generator (e.g. "run soatool on X", "use the old soatool", "the per-template SOA tool"), to generate, produce, draft, or process a Statement of Advice, SOA, OFA, or advice document from a Fact Finder using the legacy templates. Also use when asked to read or extract data from a KYC File Note with this tool.

**OFA terminology:** "OFA", "ongoing fee arrangement", "ongoing services agreement", and "ongoing fee agreement" all refer to the same document and are treated identically throughout this skill.

---

## Dependencies

Before first use, check that the Python libraries are installed. If not, install them:

```bash
pip3 install python-docx python-calamine
```

The processor will also check at runtime and print an install hint if dependencies are missing.

### One-time setup — pin the shared template folders (prevents cloud-only failures)

The SOA/OFA templates are read on every run. If OneDrive keeps them **cloud-only**
("Files On-Demand"), a headless read fails. Prevent this once, on <ops-host>: in
**Finder**, right-click the `Finalised Templates` folder → **"Always Keep on This
Device."** The runtime hydration below is the safety net for client files that can't be
pinned ahead of time.

---

## Workflow

### Step 1 — Locate the files

You need the following files. If paths are not provided, search OneDrive using the standard Brightday paths below. Confirm all paths before proceeding.

⚠️ **OneDrive "Files On-Demand" (cloud-only files).** OneDrive lists files whose bytes
are **not** on local disk (cloud-only placeholders). They show up in `ls`/`glob`, but a
headless read (python-docx, python-calamine) gets a stub or raises `EDEADLK` ("Resource
deadlock avoided"). **Do not improvise ad-hoc Python file-read workarounds** — the
processor now hydrates its own inputs automatically before reading and reports any that
are cloud-only. If you must hydrate a file yourself during discovery, use the documented
nudge: `open` its **containing folder** in Finder, `sleep 5`, then retry.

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
| SOA Template | Yes | .docx | Word template containing `{{code}}` placeholders |
| KYC File Note | No | .docx | Pre-fills risk profile, scope flags, and client goals |
| OFA Template | No | .docx | If provided, an OFA is generated alongside the SOA. Template filename: `Ongoing Fee Agreement and Consent Form BDA.docx`. Also referred to as ongoing fee arrangement, ongoing services agreement, or ongoing fee agreement. |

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

**Section toggles** (all default to false — only set true if the adviser confirms):

| Toggle | Effect |
|---|---|
| `no_insurance` | Removes insurance advice sections |
| `no_trauma` | Removes trauma cover sections |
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

If `inscalc_output` is provided in the config, the processor also reads the inscalc results JSON and populates:

| Key | SOA placeholder |
|---|---|
| Life DIME table | `{{InsuranceNeedsAnalysis}}` |

The `{{InsuranceNeedsAnalysis}}` placeholder is replaced with a formatted Word table containing the full Life Insurance (DIME method), TPD (Needs Checklist), and Income Protection calculation tables — matching the layout used in the Needs Analysis section of the SOA. If `inscalc_output` is not provided, `{{InsuranceNeedsAnalysis}}` remains as a raw placeholder for manual completion.

**⚠️ Honour the inscalc integrity gate.** Before using the needs-analysis figures, read the `validation` block in the inscalc results JSON (added by inscalc's `validate_inscalc.py`). **If `validation.status == "FAIL"`, do not build the SOA on those figures** — stop and tell the user the needs analysis failed its integrity gate (list the `FAIL` flags); the calculator must be fixed and inscalc re-run first. For each `CONFIRM` flag (e.g. income-replacement Life without a confirmed dependant, or a sole-provider income-replacement decision), surface it as a **red adviser-review prompt** in the needs-analysis section rather than silently adopting the figure. Never present an over-/under-insurance figure the gate flagged without the adviser's recorded decision.

Goals with empty text remain as raw `{{code}}` placeholders in the output for the adviser to complete manually.

### Step 3.5 — Pre-generation review (Brightly suggestions)

Before generating any documents, review the collected data — Fact Finder, KYC note, and confirmed adviser options — and check for anything that looks incomplete, inconsistent, or potentially wrong.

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

It prints JSON. Start with **`ready_to_generate`** (bool) and **`summary`** — the go/no-go.
Then:
- **`resolved`** — what soatool will use (client, platform, model, risk profile, balance,
  scope, full/partial rollover, and the inscalc `assessed_needs` Life/TPD/IP/Trauma).
  Show this to the paraplanner to confirm.
- **`decisions`** — questions that need the paraplanner's judgement, each with `options`
  and a `suggested` value + `why`. Present these (e.g. the insurance **scenario** 1–7, the
  **High Growth vs High Conviction** model, whether to supply the **OMNILife quote + OFA
  adviser fee**). Ask the paraplanner; do not guess when `suggested` is null.
- **`data_issues`** — data-quality problems the paraplanner must fix in the Fact Finder /
  KYC first (missing balance/income, scope conflicts, missing beneficiary, placeholder data).
- **`additional_documents`** + **`helpful_data`** — other documents found anywhere in the
  client folder and what each is good for. **Read the relevant ones to fill gaps** before
  generating. In particular **super/fund statements and screenshots/images are regular,
  primary inputs — always read them**: they carry the current fund's investment option,
  balance, insurance and ICR (current-side fee comparison + holdings) that the Fact Finder
  may not fully capture. Also read Morningstar (current ICR/holdings), ProductRex
  (features/s947D) and any OMNILife quote (recommended insurer/premiums).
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
- `allocation_xlsx` — override the bundled allocation spreadsheet (else the bundled copy).
- `fee_scenario` — fee-comparison scenario JSON; runs the fee calc before generation to
  set `dash_costs_more` and populate `{{PlatformProductTable}}`.
- `dash_costs_more` — `true`/`false` manual override (normally derived from `fee_scenario`).
- `acclaim` — `true` if the client is from the Acclaim purchased book (else from the KYC).
- `current_option` / `current_5yr_return` — the current fund's investment option and its
  5-year annualised net return, **as read from a super statement or screenshot**; they flow
  into the current-fund row of the performance table (left red for the adviser if omitted).

Every generated SOA has its Word comments stripped and the platform PDS/TMD tables and
risk allocation table generated automatically.

**Config format (full / explicit):**

```json
{
  "fact_finder":    "/absolute/path/to/FactFinder.xlsx",
  "soa_template":   "/absolute/path/to/Master_SOA_Template.docx",
  "kyc_note":       "/absolute/path/to/KYC_FileNote.docx",
  "ofa_template":   "/absolute/path/to/OFA_Template.docx",
  "platform":       "Pearl Plus",
  "model":          "High Growth",
  "risk_profile":   "High Growth",
  "scenario":       "2",
  "rollover_type":  "Full",
  "no_insurance":   false,
  "no_trauma":      false,
  "no_salsac":      false,
  "insurance_only": false,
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

Omit `kyc_note`, `ofa_template`, `inscalc_output`, or `brightly_suggestions` keys if those files are not provided. If `output_dir` is omitted, output is saved to the same folder as the Fact Finder.

**Standard output location:** Always set `output_dir` to a `Brightly` subfolder under the client's folder. Example:
`/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/New Business Clients/<ClientName>/Brightly`

**Run the processor:**

```bash
python3 soatool.py --config /tmp/soatool_config.json
```

Run with `workdir` set to this skill's directory.

The processor prints progress lines followed by:
```
OUTPUT: /path/to/Brightly/SOA_Draft_ClientName_YYYYMMDD.docx
```
or, when an OFA template is included, two OUTPUT lines (no zip):
```
OUTPUT: /path/to/Brightly/SOA_Draft_ClientName_YYYYMMDD.docx
OUTPUT: /path/to/Brightly/OFA_Draft_ClientName_YYYYMMDD.docx
```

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
- **Recommended product** — DASH Super Simplifier + the **Pearl portfolio** being recommended in this SOA. The family comes from the advice/template (Pearl Lite = Pearl X SAA, Pearl X = Pearl X DAA, Pearl Plus) and the risk profile is the one confirmed in Step 3 (e.g. Risk Profile "High Growth" → "Pearl X High Growth"). If the family is ambiguous, ask the adviser.
- **Adviser fee** — the ongoing arrangement from the OFA / config.

The fee skill saves `Fee Comparison - [Client Full Name].docx` and `.xlsx` to the client's `Brightly\` folder.

If it completes, add its output paths to the Step 6 report. If it fails for any reason (e.g. missing Fact Finder investments, LibreOffice/openpyxl unavailable, recommended portfolio unclear), report the SOA as done and tell the user:

> "SOA draft saved. The fee & product comparison could not be completed automatically — run 'run fee skill on [Client Full Name]' to produce it when ready."

### Step 5.6 — Log the run

Append one entry to the client's shared changelog (`[ClientFolder]/Brightly/changelog.json`
— read by `soa-compliance-check` and shared with every skill in the pipeline; the
`client-fee-comparison` sub-run from Step 5.5 already logs its own entry, so don't
duplicate its flags here). Write a JSON file and append it:

```bash
python3 ~/.openclaw/workspace/skills/soatool/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

**Log the run even if generation failed or was incomplete.** Set `status`:
`completed` on a clean draft; `partial` if the draft still contains any `[FLAG]`
markers (note the shortfall in `flags`/`notes`); `failed` if the SOA could not be
produced. Append from a point that always runs, so a crash still records the truth.
(Absolute path above — no longer depends on `workdir`.)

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
- The full output path(s) — the SOA, OFA (if any), and the Fee & Features comparison (.docx + .xlsx) from Step 5.5
- Whether it is SOA only or SOA + OFA (both saved as separate files in the `Brightly` folder)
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

These codes are populated automatically when an OMNILife insurance summary (`.doc` or `.docx`) is found in the client folder. If no file is found, all codes below remain as raw `{{code}}` placeholders.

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

Goals (unless provided via KYC note or config), needs analysis figures, salary sacrifice tables, super fund performance tables, specific insurance recommendation details, and any `{{code}}` not in the mapping list.

## Conditional sections

The processor automatically removes document sections based on client data (e.g. age, balance, insurance presence) and the section toggles you set. Scenario blocks for scenarios not selected are also removed automatically.
