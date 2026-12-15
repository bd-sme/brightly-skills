# Master SOA — Readiness Checklist

Goal: instructing Brightly **"run soatool on [client]"** produces the closest-possible-to
client-ready SOA — everything auto-populated, only genuine human decisions left as visible
red prompts.

## ✅ Done (proven on synthetic + one real client)
- Collapse 12+ templates → 1 master (MDA on/off is a single toggle)
- Risk allocation table **generated** from the spreadsheet + plain-English variance commentary
- Internal Word comments stripped from every output (helps all existing templates too)
- Client-tailoring conditionals: single/couple, Acclaim (from KYC), MDA action-item row, DASH cost-note
- Two-axis model-vs-risk-profile wording (High Conviction → High Growth profile)
- Fee comparison can run **before** generation → sets the cost narrative + product table (when a scenario is supplied)

## 🔴 Blocking (must-have before any client use) — ALL DONE
- [x] **Platform library** (M1) — correct product naming per platform + per-platform/model PDS & TMD tables harvested and injected. Fixed a naming defect the current templates still have.
- [x] **Auto-orchestration** (M2) — `run soatool on [client]` needs only the client folder: auto-locates FF/KYC/inscalc/quote and derives platform/model/scope/scenario/acclaim from the KYC. (Fee scenario is still adviser-assembled — needs the OFA fee.)
- [x] **Internal consistency (single-source)** (M3) — recommendation numbering fixed & dynamic (1,2,3,4 not 1,2,3,3); needs-analysis figures single-sourced from inscalc; honest Life/TPD linked-structure wording; single-beneficiary pluralisation. Recommended figures single-sourced from the OMNILife quote.

## 🟡 Important (compliance + ChatGPT quality)
- [x] PDS/TMD injection points (`{{ModelPDSTable}}`/`{{ModelTMDTable}}`) — done (M1)
- [x] `{{Scenario1optin}}` typo — fixed (M4, case-insensitive)
- [x] Leaked adviser instructions in the body — converted to red prompts (M4)
- [x] Trauma/IP scope-out residue — already handled by existing `{{DeleteIfNoScopedTrauma}}`; child-raising (#6) lives in inscalc not the template; `[Any/Own]` not present in the master
- [ ] Remaining injection points: `{{PlatformFeeTable}}` (fee recipient breakdown), `{{ModelStrategyNarrative}}` (per-model strategy paragraph)
- [ ] Fee scenario auto-assembly (needs OFA adviser fee) so `{{PlatformProductTable}}` + `dash_costs_more` fill without the agent
- [ ] Run `soa-compliance-check` (qacheck) on output + a hidden-text / prompt-injection scan

## ⚪ Finishing / process (always required)
- [ ] Fields filled by the wider workflow: OMNILife quotes, inscalc figures, salary-sacrifice, `{{ClientQuote}}`, `{{Beneficiary}}`
- [ ] Appendix / TOC / action-item renumbering after conditional removals
- [ ] Adviser + Responsible Manager sign-off (every draft is red-flagged; the tool never lodges)
- [ ] Regression suite across all platform × model × scenario combinations
- [ ] Deploy to Brightly (branch → master → manual push to the Mac Mini)

## Build sequence (milestones)
1. **M1 — Platform correctness**: tokenise product names + build the platform library so any platform reads correctly.
2. **M2 — One-instruction orchestration**: `run soatool on [client]` auto-runs fee/inscalc/OMNILife and picks platform/model.
3. **M3 — Single-source consistency**: numbering, IP, Life/TPD, pluralisation.
4. **M4 — Scope-out residue & unforced choices**.
5. **M5 — QA pass, renumbering, red-prompt sweep, regression suite**.
