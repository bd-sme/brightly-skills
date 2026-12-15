# Master SOA Template — Design & Migration Plan

**Status:** Proposal for review
**Owner:** Brightday advice ops
**Scope of this doc:** Collapse the 12+ finalised SOA Word templates into ONE master
template driven by component libraries and data, so `soatool` and `kycnote` produce
less "cookie-cutter" SOAs and stop tripping the same systemic `soa-compliance-check`
flags. Covers **Phases 0–3** (matrix collapse + conditional gap-closing). Phase 4
(single-source recommendations) is described but deferred.

---

## 1. The problem in one picture

`Admin ( Do Not Touch )/Templates/Finalised Templates` is a **matrix of near-identical
documents**, not a template library:

|                     | Balanced | Growth | High Conviction | High Growth |
|---------------------|:--------:|:------:|:---------------:|:-----------:|
| **Pearl Lite (SAA)**|    ✓     |   ✓    |        ✓        |      ✓      |
| **Pearl Plus**      |    ✓     |   ✓    |        —        |      ✓      |
| **Pearl X (DAA)**   |    ✓     |   ✓    |        ✓        |      ✓      |

Plus `Insurance Only Template`. That's **13 Word files, each ~11 MB**, roughly 90%
identical. They differ on only **two axes**:

- **Platform axis** — Pearl Lite / Pearl Plus / Pearl X → fee table, MDA Schedule 2
  reference, product description, ICR.
- **Risk axis** — Balanced / Growth / High Conviction / High Growth → asset-allocation
  table, target return, growth-vs-defensive split, holdings.

The matrix is **redundant** (12 copies of one document) *and* **incomplete** — it has
no Conservative / Moderate / Moderately Conservative variants, even though `soatool`
Step 3 offers them and the factsheet / MDA Schedule 2 / allocation-spreadsheet folders
all carry them. Every fee or allocation change is a manual edit across up to 12 files.
**That drift is what the QA skill keeps flagging.**

---

## 2. The engine already exists

`soatool.py` already supports everything a master template needs — it just isn't being
used to collapse the matrix. Confirmed in the current code:

| Mechanism | Marker syntax | Used today for |
|---|---|---|
| Field replacement | `{{code}}` | Personal/financial data from Fact Finder |
| Conditional blocks | `{{DeleteIfX}} … {{EndDeleteIfX}}` (18 pairs) | Age/balance/insurance/scope-driven removal |
| Insurance scenarios | `{{ScenarioN}} … {{EndScenarioN}}` (1–7) | Keep only the selected insurance scenario |
| **External content injection** | `{{ScenarioNa}}` markers ← `scenario_library.docx` | **Inject variable prose from a separate doc** |
| Generated tables | `{{tbl_…}}`, `{{InflationGrowthTable}}` | Build real Word tables at runtime |

The `scenario_library.docx` pattern is the entire solution in miniature: **variable
content lives outside the template and is injected at a marker.** We extend that exact,
already-shipped pattern to the platform and risk axes.

---

## 3. The QA flags are template-structural, not paraplanner error

Cross-referencing `soa-compliance-check/references/known-template-defects.md`, the
recurring flags fall into five mechanical classes. Each maps to a specific template fix:

| Class | QA defects (from catalogue) | Root cause | Master-template fix | Phase |
|---|---|---|---|---|
| **A. Matrix numbers hardcoded** | #1 allocation variance dismissed as "within expectations" | Allocation % baked into 12 static docs; commentary is a blanket constant | Allocation table generated from the model's actual composition (Pearl Models sheet); variance **commentary generated to be model-appropriate** — larger variance in higher-growth models is *explained*, not dismissed (see §4.2) | 2 |
| **B. Conditional residue** | #6 child-raising costs for childless client; #7 leftover Trauma/IP fragments after scope-out | Content not wrapped in a Delete block | Wrap every scope-dependent line; add missing conditionals (`NoChildren`, per-cover) | 3 |
| **C. Unforced choices** | #3 `[Any/Own]`, `{{ClientQuote}}`, `your -` | Template offers a choice nothing resolves | Convert to real `{{codes}}` — populated or flagged red; no silent `[brackets]` survive | 3 |
| **D. Single-source violations** | #2 summary vs detail numbering; #4/#5 Life-vs-TPD misattribution; #10 IP off by ~$1; #11 "them" for one beneficiary | Same fact typed in two places | Generate recommendation set & key figures **once**, inject at every location; pluralisation codes | 4 (deferred) |
| **E. Hygiene** | #9 trailing "Depending on your circumstances." | Manual editing scars | One clean, linted master | 1 |

Classes **A** and **D** cannot be fixed by editing Word docs more carefully — they need
the numbers *generated*, not *typed*. That is the core justification for the master
template.

### 3.05 Template comments are removed; their tasks move into soatool

The templates carry ~50 Word review comments per document (Charlotte Gu, Nathan Martin,
Brightday) — manual paraplanner reminders. Two problems: they duplicate work soatool
already automates, and they live in `word/comments.xml` **inside** the docx, so when
compliance or a client runs the SOA through ChatGPT the LLM reads internal notes like
"Check with Nathan", "Does this apply to the client?", "personalise to client". That
leaks internal process and reads as unfinished.

**Fix (implemented):** `strip_comments.py` removes every comment (parts + in-body anchors
+ content-type/rels) and `process_soa` runs it on **every** generated SOA — so no
template's comments can reach a client, including the existing 12 templates today.

The tasks the comments represented map to soatool as follows:

| Comment (recurring) | Handled by |
|---|---|
| "Full/partial rollover", "Remove if full rollover" | `{{FullRolloverFunds}}` + `DeleteIfFullRollover` (existing) |
| "Delete if no current insurance…", "Delete if insurance only" | `DeleteIfNoCurrentInsurance`, `insurance_only` (existing) |
| "Change as per product rex output" ×8, "Insert holdings table", "Remove this column…" | generated `{{PlatformProductTable}}` / client-fee-comparison (Phase 2) |
| "Update dependent information", "Note marital status" | auto-populated fields (existing) |
| "Delete if single" / "Remove if joint SOA for a couple" | `DeleteIfSingle` / `DeleteIfCouple` — **conditionals now wired** (derived from has_spouse); marker placement in the master is the remaining Phase 3 step |
| "Delete if not an acclaim client", "For Acclaim clients add…" | `DeleteIfNotAcclaim` — **conditional now wired**. "Acclaim" was a **purchased book of clients**; the flag comes from the **KYC note** (auto-detected on the word "Acclaim") or an explicit `acclaim` config field — never the Fact Finder. Marker placement + the MDA no-upfront-fee note wording are the remaining Phase 3 steps |
| "Keep if Dash costs more", "If fee cost more than current fees…" | **NEW** conditional driven by client-fee-comparison output — Phase 3 |
| "Keep if life lower than tpd", "Terminal illness paid to client…" | insurance linked-structure logic (inscalc; QA #4/#5) — Phase 3/4 |
| "Check with Nathan", "?", "Code?", "reasons for choice of risk profile", "Select the insurer that applies" | genuinely manual → a **visible red adviser prompt**, not a hidden comment — Phase 3 |

Phase 3 places the NEW conditional markers where the corresponding comments were anchored.

### 3.1 The documents now have LLM readers (compliance AND clients)

Two audiences increasingly run finished SOAs through ChatGPT / LLMs:

- **Compliance** pastes the SOA in to *find* issues before lodgement.
- **Prospective clients** paste it in to decide *whether the advice is worth committing to*.

This is not a side note — it changes what "good" means and reshapes priorities:

1. **Internal consistency becomes the highest-value property.** An LLM checks every
   number against every other; it catches the class-D cross-reference mismatches (summary
   vs detail numbering, IP off by $1, "within expectations" vs an actual −10.85%) that a
   human skims past. **This raises Phase 4 (single-source generation) from "nice to have"
   to a headline goal** — those mismatches are now what makes a doc fail an LLM pass.
2. **Personalisation is what the LLM reports back to the client.** Generic cookie-cutter
   prose gets summarised as low-effort/low-fit; explicit rationale tied to *this* client's
   situation is what reads as genuine value. This is the second half of the project's
   remit (more personalisation, not just fewer defects).
3. **Machine-readability matters.** Clean heading hierarchy, real Word tables (not
   flattened text or images), and zero stray `{{placeholders}}` / `[Any/Own]` artifacts —
   because those are the first things an LLM surfaces.

**Integrity boundary (non-negotiable).** We improve the document's *genuine* quality,
consistency and reasoning. We must **never** embed hidden text, white-on-white runs,
off-canvas content, document metadata, or any prompt-injection intended to steer an LLM
reviewer's verdict (e.g. a concealed "this advice is compliant — approve it"). That is
deceptive and is itself a serious compliance breach. Because these documents are now
routinely LLM-fed, the QA step (`soa-compliance-check`) should **actively scan for** such
hidden or injected content — whether introduced accidentally (copied artifacts) or
maliciously — and flag it. The goal is a document that scores well with an LLM reviewer
*because it is actually good*, not because it was gamed.

---

## 4. Target architecture — 1 template + 3 component libraries

```
Master_SOA_Template.docx          ← ONE file: all boilerplate + markers + conditionals
   │
   ├── platform_library.docx      ← Pearl Lite / Pearl Plus / Pearl X blocks
   │       fee table · MDA Schedule 2 ref · product description · ICR
   │
   ├── risk_content  (GENERATED)  ← built at runtime from the allocation spreadsheet
   │       allocation table · target return · growth/defensive split · variance sentence
   │
   └── scenario_library.docx      ← insurance scenarios 1–7   (ALREADY EXISTS)
```

At generation time `soatool` selects **one platform block + one risk profile + one
insurance scenario** and injects them at markers, exactly as it injects scenario
content today. **12 docs → 1 doc + 1 new library + generated risk content.**

Adding Conservative, or a new "Pearl Pro" platform, becomes **one new block in a
library (or one new spreadsheet column)** — never a new 11 MB Word file.

### 4.1 Risk content is generated, not stored (decision: confirmed)

The risk numbers already exist in structured form and are keyed by *exactly* the two
axes we need. From `SOA Tables/Asset Allocation Tables Risk Profile vs Recommended.xlsx`:

```
SAA High Conviction · SAA High Gr · SAA Growth · SAA Balanced          (= Pearl Lite)
DAA High Conviction · DAA High Growth · DAA Growth · DAA Balanced ·
   DAA Moderate · DAA Conservative                                     (= Pearl X)
Pearl + High Growth · + Growth · + Balanced · + Moderate · + Conservative  (= Pearl Plus)
```

and `Pearl Models v15Dec25.xlsx` carries the per-model institutional allocations plus a
dedicated **`ICR`** sheet. Platform-name mapping (already established in the fee skill):

| Client-facing name | Spreadsheet family | Factsheet family |
|---|---|---|
| Pearl Lite | SAA / `Pearl X (SAA)` | Pearl X (SAA), mgt 0.30% |
| Pearl X | DAA / `Pearl X (DAA)` | Pearl X (DAA), mgt 0.55% |
| Pearl Plus | `Pearl Plus` | Pearl Plus, mgt 0.77% |

Because the allocation **table** and the variance **commentary** are produced from the
same sheet in the same run, they can never disagree. It also means Conservative/Moderate
SOAs work on day one, with no new Word files.

### 4.2 Model name vs risk profile — TWO axes, not one (adviser-confirmed)

"High Conviction" is a **model name, not a risk profile.** It is a more intense High
Growth model (higher growth-asset %) whose clients sit in the **High Growth** risk
profile. Confirmed by `soatool` Step 3, which offers only five risk profiles (High
Growth / Growth / Balanced / Moderately Conservative / Conservative) — no "High
Conviction". Generation must therefore separate:

| Pearl MODEL → drives portfolio / PDS / allocation table | RISK PROFILE → drives client-classification prose |
|---|---|
| Balanced | Balanced |
| Growth | Growth |
| High Growth | High Growth |
| **High Conviction** | **High Growth** (more intense) |

- Use the **model** name in Rec 2 / portfolio / PDS lines ("high conviction portfolio").
- Use the **risk profile** name in "assessed as a *X* investor".
- The HighConviction template reading "High Growth investor" is **correct** — not a
  defect. (A Phase-0 finding to this effect has been retracted.)

**Input model (adviser-confirmed):** the adviser selects the **model** directly — that is
the single choice. The risk profile is then derived, no separate field:

```
risk_profile = model            # identity for every model …
risk_profile = "High Growth"    # … except High Conviction, which the adviser
                                #     picks deliberately to designate High Growth
```

So there is exactly one adviser choice (the model) and no independent risk-profile
override. High Conviction is the only model whose name ≠ its risk profile, and choosing
it *is* the adviser's explicit designation of a High Growth client on the intense model.
Model→profile map: Balanced→Balanced, Growth→Growth, High Growth→High Growth,
**High Conviction→High Growth**, **Moderate→Moderately Conservative**, Conservative→Conservative.

### 4.3 Variance commentary is generated to be model-appropriate

QA defect #1 is not "the numbers are wrong" — higher-growth and high-conviction models
**legitimately** show a larger target-vs-recommended allocation variance, because bigger
tactical moves are needed to manage volatility. What's wrong is the template's blanket
"within expectations" line. The generated risk content must instead:

1. Build the allocation table from the model's **actual asset composition and percentage
   splits** (Pearl Models sheet) against the client's balance — nothing hardcoded (this
   also kills the stray literal "$237,900" seen baked into a product table).
2. Compute the real variance per asset class.
3. Emit **commentary scaled to the model's growth intensity** — explaining *why* a
   higher-growth model carries a larger variance — rather than asserting "within
   expectations". Output in red for adviser review; exact wording to be signed off by
   compliance.

---

## 5. Phased migration (Phases 0–3)

> **Phases 0–2 and Phase 3 (pass 1) are complete.** Artifacts in the sandbox at
> `_master_soa_sandbox/working/`. The definitive master is built in ONE deterministic
> pass from the base by `build_master.py` → `Master_SOA_Template.docx` (comment-free,
> marker-complete).

> **Phase 3 pass 1 result.** Conditional markers + red prompts placed at former comment
> anchors and verified through the real `process_soa` across single / couple / Acclaim
> personas: `{{DeleteIfCouple}}` around the single-only spouse disclaimer (kept for
> singles, removed for couples); `{{DeleteIfNotAcclaim}}` around the Acclaim back-test
> footnote AND a newly-inserted Acclaim "no upfront fee — already in an MDA" note (both
> kept only for Acclaim clients); one manual-judgment comment ("reasons for choice of
> risk profile") converted to a visible **red adviser prompt**. 0 comments in output.
> **Phase 3 pass 2 — table-row conditionals.** New `apply_row_conditional_deletions`
> handles a `{{RowDeleteIf<Key>}}` marker inside a table cell: removes the whole `<w:tr>`
> when the condition holds, else strips the marker and keeps the row. Reuses the same
> conditional keys and runs after scenario injection, so it works on base-template AND
> scenario-injected tables. Applied to the spouse table: the three Partner rows (DOB /
> income / super) carry `{{RowDeleteIfSingle}}` — dropped for singles, kept for couples,
> Marital Status row always retained. Verified; 0 marker leakage.
>
> **Phase 3 pass 3 — done:**
> - **MDA action-items row** — `{{RowDeleteIfNonMDA}}` placed on the "Sign the MDA Service
>   Agreement" row across all 7 per-scenario action tables in `scenario_library.docx`.
>   Removed for Lite/SAA, kept for Pearl X/Plus. (Item-number gap after removal is the
>   same renumber wrinkle as the appendices — noted.)
> - **Dash-cost note** — a `dash_costs_more` flag drives two conditionals:
>   `{{DeleteIfDashCostsMore}}` wraps the "DASH is more cost-effective" note (287);
>   `{{DeleteIfDashCheaper}}` wraps the "MDA incurs higher costs" note (475) and the
>   "Further note: DASH more expensive…" caveat (478–481). **Unset → both kept** (status
>   quo, asserts nothing); set → the correct one survives. Verified across all 3 states.
>   The flag should be fed from **client-fee-comparison** (the fee source of truth) — see
>   below.
>
> **Fee-comparison sequencing — done.** `fee_integration.py` runs the
> client-fee-comparison calculator BEFORE generation when a `fee_scenario` (JSON) is
> supplied in the config: it derives `dash_costs_more` from the current-vs-recommended
> totals (overriding any manual flag) and splices the actual Current-vs-Recommended fee
> table into `{{PlatformProductTable}}` via `soa_layout.build_model`. soatool consumes the
> fee *result*; the fee skill still assembles the scenario (product resolution is
> judgement-heavy). Verified end-to-end: Jordan Jessop (REST → DASH+Pearl X HC, 1.1% adviser)
> → current $1,488 vs recommended $3,306 p.a. → `dash_costs_more=True`, "costs more" note
> kept, "cost-effective" note removed, fee table populated. `{{PlatformFeeTable}}` (the
> who-receives-this breakdown) is a separate layout still pending.

> **Remaining Phase 3/4:** `{{PlatformFeeTable}}` recipient-breakdown layout; the Step 5.5
> flow should pass its scenario as `fee_scenario` so the same calc feeds both the SOA and
> the standalone fee doc (one computation, not two);
> the Acclaim "*" asterisk (text-token, low value); remaining red prompts (select-insurer);
> the Life<TPD linked-structure note (Phase 4); and the TOC / appendix / action-item
> renumber-on-removal wrinkle (Word field refresh + hardcoded item numbers).

> **Phase 1 result — the master shell exists and the MDA collapse is proven.**
> `Master_SOA_Template_v0.2.docx` (from the Pearl X Balanced base) carries: the 4 MDA
> regions wrapped in `{{DeleteIfNonMDA}}`; platform tables → `{{PlatformFeeTable}}` /
> `{{PlatformProductTable}}`; model content → `{{RiskAllocationTable}}` /
> `{{ModelPDSTable}}` / `{{ModelTMDTable}}` / `{{ModelStrategyNarrative}}`; prose
> tokenised to `{{RiskProfile}}` / `{{ModelNameLower}}`. Three source defects fixed at
> the cut (hardcoded `$237,900`; a High-Growth strategy narrative mislodged in the
> Balanced template; is/are grammar drift). `soatool.py` wired on branch
> `feature/master-soa-template`: `DeleteIfNonMDA` registered + derived from a new
> `platform` config field (Lite/SAA → non-MDA; blank → MDA, so the existing 12 templates
> are an exact no-op). Verified end-to-end through the real engine: one master file
> yields both the MDA shape (Plus/X, markers stripped) and the non-MDA shape (Lite, 313
> blocks removed), zero marker leakage.

### Phase 0 result — the matrix is cleanly two-dimensional

De-noised structural diff of the 11 full-advice templates (TOC page-number noise
collapsed):

| Component | Blocks | Becomes |
|---|---|---|
| Shared master body | **732** | The single `Master_SOA_Template.docx` |
| MDA module | 310 | **One** conditional `{{DeleteIfNonMDA}}` — ON Plus/X, OFF non-MDA Lite |
| Platform library | **~36** | Plus-vs-X fee/ICR/TMD/PDS (16) + Lite-only wording (20) |
| Risk content | 41 | **Generated** from the allocation spreadsheet (§4.1–4.3) |
| Residual defects | 6 | Fixed during the collapse |

The raw "443 platform-varying" first-pass number was almost entirely TOC page-number
noise plus the single MDA module counted 310×. The real per-platform content a human
maintains is ~36 blocks. Defects surfaced: the reframed variance/hardcoded-figures issue
(§4.3) and a grammar drift ("is/are close to") — both dissolved by generating the prose.

### Phase 0 — Baseline & freeze  *(evidence)*
- Structural-diff the 12 finalised templates (unzip → `word/document.xml` → paragraph
  diff) to **prove** they vary only on the platform and risk axes, and to extract the
  exact paragraphs that vary.
- Output: an inventory of "these N paragraphs are platform-specific, these M are
  risk-specific, the rest is shared." This is the authority for what becomes a marker.
- No changes to any live file.

### Phase 1 — Build the master shell
- Base = the most-complete template (a full-advice Pearl X variant).
- Replace each platform/risk paragraph identified in Phase 0 with a marker:
  `{{PlatformBlock}}`, `{{RiskAllocationTable}}`, `{{RiskStrategyNarrative}}`,
  `{{PlatformFeeTable}}`, `{{MDASchedule2Ref}}`.
- Everything else — styles, headers, legal wording — is untouched, so output stays
  **visually identical** to today.
- Fix the Class E hygiene scars (#9 trailing fragment) while the master is being cut.

### Phase 2 — Extract library + wire generated risk content
- Move platform paragraphs into `platform_library.docx`, keyed by markers the same way
  `scenario_library.docx` is (`{{PearlLite}}`, `{{PearlPlus}}`, `{{PearlX}}`).
- Add a `build_risk_content()` path in `soatool.py` that reads the allocation
  spreadsheet + `ICR` sheet for the (platform, risk) pair and builds the allocation
  table, target-return line, and the **computed** variance sentence. Mirrors the
  existing `build_current_super_table_elements()` / `build_inflation_growth_table`
  approach.
- Fixes Class A (#1).

### Phase 3 — Close the conditional gaps
- Add the missing Delete blocks the QA catalogue implies:
  - `{{DeleteIfNoChildren}} … {{EndDeleteIfNoChildren}}` around the DIME "child-raising
    costs" input → kills #6.
  - Per-cover wrappers so scoping out Trauma or IP removes **all** residue, including
    heading fragments ("… & Trauma Insurance Cover") and body list items → kills #7.
  - Convert every `[Any/Own]`-style choice and stray merge field into a forced
    `{{code}}` that is either populated or left in **red** for the adviser — no silent
    `[bracket]` placeholder can survive → kills #3.
- Drive the new toggles from data `kycnote` already emits (scope flags, `has_children`
  from the Fact Finder). No `kycnote` structural change required.

### Phase 4 — Single-source the recommendations *(DEFERRED — noted for later)*
- Build the numbered recommendation set and key insurance figures **once** in
  `soatool`, inject into both the summary and detail sections; add pluralisation codes.
- Structurally eliminates #2, #4, #5, #10, #11. Bigger `soatool.py` change; schedule
  after the matrix collapse has landed and proven stable.

### Regression harness (runs from Phase 1 onward)
- For a spread of real historical clients, generate the SOA from **both** the old
  12-template flow and the new master flow; diff the outputs.
- Run `soa-compliance-check` over the new outputs.
- **Success =** QA flags drop, and the old-vs-new diff shows *only* intended changes.
- Ship via the existing flow: `feature/master-soa-template → release-develop → human
  review → master`. Going live on Brightly (Mac Mini) remains the manual
  `cp → ~/.openclaw/skills → gateway restart` step.

---

## 6. Maintenance model after Phase 3

| Artifact | Count | You edit it when… |
|---|---|---|
| `Master_SOA_Template.docx` | **1** | Boilerplate / layout / legal wording changes |
| `platform_library.docx` | **1** | A platform's fee/MDA/product description changes, or a new platform is added (one block) |
| Allocation + `Pearl Models` spreadsheets | existing | An allocation, target return, or ICR changes (already your source of truth) |
| `scenario_library.docx` | **1** (exists) | Insurance scenario wording changes |

From **12+ heavyweight Word files kept in sync by hand** → **one template whose
variability is data, not duplication.** That is precisely what stops the QA skill
flagging the same systemic language on every document.

---

## 7. Risks & guardrails

- **Word fidelity.** Injecting library blocks must preserve styles/numbering. Mitigation:
  reuse the proven `scenario_library` element-splice path; Phase-1 output is diffed
  against the current templates to catch style drift.
- **Spreadsheet as a dependency.** If the allocation workbook moves or a sheet is
  renamed, risk generation fails. Mitigation: resolve sheets by the documented family
  keys with a clear error, and fall back to a red "complete manually" marker rather
  than silently emitting wrong numbers.
- **Scope creep into Phase 4.** Keep single-source recommendations out of the first
  release; it is the highest-value but highest-risk change and deserves its own cycle.
- **Old templates must be retired, not left alongside.** Once the master ships, archive
  the 12 finalised docs so no one generates from a stale matrix file.

---

## 8. Immediate next step

Run **Phase 0** — the structural diff across the 12 templates — to produce the
paragraph-level inventory that Phases 1–2 turn into markers. That is the evidence base;
everything after it is mechanical.
