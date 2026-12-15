# Master SOA — How-To Guide & What Happens

The master template + upgraded `soatool` skill produce a Statement of Advice from one
instruction, with the paraplanner responsible for **data sanitisation** and **answering a
few decisions** — not for editing the output.

---

## Part A — How to use it (paraplanner)

### 1. Kick it off
In Brightly, say:

> **run soatool on [Client Name]**

That's it. You don't gather files or build a config — Brightly finds everything in the
client's folder.

### 2. Read the pre-flight
Brightly runs a **pre-flight** and shows you:

- **Ready to generate?** — a clear go/no-go, e.g. *"3 decisions to confirm and 1 data
  issue to clear."*
- **Resolved** — what it will use (platform, model, risk profile, balance, rollover,
  scope) plus the **assessed insurance needs** and your **concessional-cap headroom**.
- **Decisions** — the only things it needs *you* to decide, each with a suggestion:
  - the **insurance scenario** (1–7),
  - the **model** (e.g. High Growth vs High Conviction),
  - whether to supply an **OMNILife quote** / where the **current holdings** come from.
- **Data issues** — things to fix in the Fact Finder / KYC first (missing balance,
  scope conflicts, a liability listed as an asset, a password-protected statement, etc.).
- **Additional documents** — super statements, screenshots, Morningstar, ProductRex it
  found, with a note on what each is good for.

### 3. Do your two jobs
1. **Sanitise the data** — fix anything in *data issues* (in the Fact Finder / KYC).
2. **Answer the decisions** — confirm or override each suggestion.

If a super statement or screenshot holds the current fund's option/return/ICR, Brightly
reads it and uses it — you don't retype it.

### 4. Generate
Brightly generates the draft into the client's `Brightly\` folder, then runs the
compliance QA check over it. You get a draft that's already platform-correct, consistent,
comment-free, and populated — you review the red-flagged items and sign off (adviser /
Responsible Manager approval is always required; this is a draft, never a lodgement).

### What you still own
- Data quality (the Fact Finder / KYC are the source of truth).
- The genuine judgement calls (the decisions above).
- Final review and sign-off, including anything left in **red** for you.

### What you no longer do
- Pick one of 12 Word templates · delete irrelevant boilerplate · fix numbering ·
  retype fund/fee/holdings figures · remove internal comments · chase the right PDS/TMD.

---

## Part B — Step by step: what happens under the hood

1. **Discover the client folder** (`autodiscover_client`) — recursively finds the Fact
   Finder, KYC note, inscalc output, insurance quote, tolerating folder/name variants
   ("Fact Find" vs "Fact Finder", quotes under "Paraplanning Research", etc.).

2. **Explore for extra data** (`scan_client_documents`) — categorises super/fund
   statements, screenshots/images, Morningstar, ProductRex, prior SOAs, and returns hints
   on what to read. Brightly reads the statement/screenshot for the current holdings.

3. **Read the KYC** (`read_kyc_note`) — risk profile, insurance scope, estate/salary-
   sacrifice scope, the Pearl family (platform), and the Acclaim flag.

4. **Read the Fact Finder** (`read_fact_finder`) — personal/financial data, super funds,
   balances, insurance, assets/liabilities; derives full vs partial **rollover** (funds
   with insurance keep a $10k balance) and all the conditional flags.

5. **Pre-flight gate** (`preflight_client`) — combines the above into `resolved`,
   `decisions` (with suggestions), `data_issues` (incl. QA #12 asset/liability integrity,
   model-suitability vs risk profile, encrypted statements), assessed needs, concessional
   headroom, preservation-age notes, and a `ready_to_generate` verdict.
   **→ paraplanner clears issues & answers decisions here.**

6. **Generate** (`process_soa`), in order:
   1. **Inject the insurance scenario** content (1–7) from `scenario_library.docx`.
   2. **Build the data-driven tables**: inflation projection; current-super table; the
      **risk allocation table** + **model strategy narrative** (from the allocation
      spreadsheet); the **PDS/TMD tables** (harvested per platform×model); the **holdings
      table** (balance split across the model's securities, rollover-aware); the **fee
      comparison** + **fee recipient** tables (when a fee scenario is supplied).
   3. **Apply conditionals** — remove blocks that don't apply (`DeleteIfNonMDA`,
      `DeleteIfSingle`/`Couple`, `DeleteIfNotAcclaim`, trauma/insurance scope, DASH-cost
      note, etc.) and **row-level** conditionals inside tables.
   4. **Renumber** the recommendations and the appendices across whatever survived, so the
      contents page, summary and detail always agree and never gap.
   5. **Populate `{{codes}}`** from the Fact Finder / KYC / inscalc / factsheet data
      (client details, balances, needs-analysis figures, current & recommended
      performance, model/platform names) — auto-populated content in **red** for review.
   6. **Strip all Word comments** from the output.

7. **AI review pass** (soatool Step 5) — flags factual contradictions against the client's
   situation; then the **fee & features comparison** (Step 5.5) is attached.

8. **Compliance vet** — Brightly runs the `soa-compliance-check` (qacheck) skill over the
   finished draft: the same tool the compliance team (and clients) use.

9. **Output** — SOA (+ OFA) saved to the client's `Brightly\` folder as a **draft** for
   adviser / Responsible Manager review and sign-off.

---

## Where the numbers come from (single source of truth)
| Content | Source |
|---|---|
| Client data, balances, assets/liabilities, rollover | Fact Finder |
| Risk profile, scope, Acclaim, platform/model | KYC note |
| Allocation table, growth/defensive split, variance commentary | Asset Allocation spreadsheet |
| Holdings $ split | Latest `Portfolio Holdings <Mon> <Year>.xlsx` in Admin Templates/SOA Tables (now Sep 2026) + client balance |
| Recommended performance | Pearl factsheet 5-yr return − MDA fee |
| Current performance / option | Super statement or screenshot |
| Needs analysis (Life/TPD/IP/Trauma) | inscalc |
| Fees (current vs recommended, recipients) | client-fee-comparison |
| Recommended insurer / premiums | OMNILife quote |
| PDS/TMD tables | harvested from the finalised templates |

Because each figure flows from one source into every place it appears, the summary,
detail, tables and contents can't disagree — which is what makes the document hold up to a
human reviewer, a compliance ChatGPT pass, and a client's own read.
