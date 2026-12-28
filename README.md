# brightly-skills

OpenClaw skills for **Brightly** — Brightday Australia's internal AI agent, running on Mac Mini M4.

---

## About

Brightly is a locally-hosted [OpenClaw](https://openclaw.ai) agent configured for internal use at Brightday Australia. It communicates through existing chat interfaces and has access to OneDrive, local documents, and internal tooling. All data stays on-device.

This repository contains the skill definitions that extend Brightly's capabilities for advice practice workflows.

---

## Skills

| Skill | Description | Status |
|---|---|---|
| [`newsoatool`](newsoatool/) | **Current default SOA/OFA generator** — single master template + component libraries (replaces the per-platform matrix). Auto-runs `client-fee-comparison`. Use for any ordinary "draft the SOA" request | Active |
| [`soatool`](soatool/) | **Legacy** per-template SOA/OFA generator (matrix of per-platform/per-profile Word templates). Use only when explicitly named; `newsoatool` is the default | Legacy |
| [`kycnote`](kycnote/) | Produces a KYC File Note (.docx) from a client fact finder and call recording — feeds into the SOA generators | Active |
| [`inscalc`](inscalc/) | Runs the Insurance Needs Analysis Calculator from a Fact Finder and KYC note — produces Life / TPD / IP / Trauma cover recommendations and a results JSON for the SOA generators | Active |
| [`client-fee-comparison`](client-fee-comparison/) | WealthSolver/ProductRex-style fee **and features/benefits** comparison (current vs recommended) across super, pension, IDPS/wrap platforms and managed funds — Word + Excel in the client's Brightly folder (RG 97 / s947D aligned). Runs as part of the SOA generators, or standalone via "run fee skill on [client]" | Active |
| [`soa-compliance-check`](soa-compliance-check/) | Pre-lodgement compliance QA over a finished SoA — checks scope, KYC↔SoA consistency, template contamination, insurance/investment/estate/fee logic, and produces a prioritised, page-referenced findings report | Active |
| [`super-insurance-tracker`](super-insurance-tracker/) | Book-wide super & insurance tracker — reads the Current Clients files into a combined HTML + Excel register. Read-only; lodges/changes nothing | Active |
| [`pearl-performance-tables`](pearl-performance-tables/) | Monthly Pearl Models & Instrument Groups performance tables from the raw workbook into styled xlsx + HTML. No client PII | Active |
| [`brightly-audit-dashboard`](brightly-audit-dashboard/) | Book-wide audit trail — aggregates every client's `Brightly/changelog.json` (who ran what, flags raised, how resolved) into one self-audited HTML dashboard, and flags logging gaps (failed runs, un-QA'd SOAs, stale flags, systemic issues). Read-only; writes only its state file + the Admin dashboard | Active |
| [`interactive-advice-page`](interactive-advice-page/) | Turns a client's finished SOA into a **draft** interactive advice page in the Brightly CRM through the Brightly connector (`get_advice_page_source`, `submit_advice_page_draft`). Rearranges the SOA's own content only; the adviser checks and sends it in Brightly. Instructions only, no scripts | Active |

---

## SOA pipeline order

The end-to-end path for a new SOA, in order, with the hard-stops and gates at
each step:

1. **[`kycnote`](kycnote/)** — produces the KYC File Note (.docx) from the Fact
   Finder + call recording. *Gate:* none — this is the entry point.
2. **[`inscalc`](inscalc/) `--client-folder <ClientFolder>`** — runs the
   Insurance Needs Analysis Calculator, writing both the assessed Life/TPD/IP/
   Trauma results JSON *and* an inputs snapshot
   (`<Client Full Name>_ff_inputs.json`) that later steps reconcile against.
   *Gate:* none itself, but skipping this step is what step 3 now catches outright
   (below), rather than letting it reach step 5's B4 check undetected.
3. **`newsoatool --preflight "<ClientFolder>"`** — the pre-flight/pre-vetting
   gate. Prints `ready_to_generate` + a `summary` (go/no-go), `resolved` inputs
   for the paraplanner to confirm, `decisions` needing paraplanner judgement
   (scenario, model, OMNILife quote/OFA fee), and `data_issues` that must be
   fixed in the Fact Finder/KYC before generating. *Gate:* resolve every
   `data_issue` and answer every `decision` before moving on — do not guess
   when `suggested` is null. **Hard refuse (exit code 2):** if insurance is in
   scope and no inscalc results JSON exists for this client, preflight refuses
   outright with a named `refuse_reason` instead of printing the normal report
   — a skipped step 2 is now caught right here, not several steps later.
4. **[`newsoatool`](newsoatool/) fill** — generates the SOA + OFA draft from
   the confirmed preflight inputs (auto-runs `client-fee-comparison` for the
   fee/features comparison). *Gate:* `UNMAPPED_CODES` is permanently empty —
   every `{{code}}` either resolves or becomes a visible `[FLAG: ...]` marker
   in the draft; nothing renders as a raw, un-flagged template code.
5. **[`soa-compliance-check`](soa-compliance-check/) `automated_checks.py`**
   — the mechanical, deterministic checks (A1/A2 template + table integrity,
   B4 sums-insured reconciliation, C1/C3 fee/commission arithmetic, C5 risk-
   profile consistency, C7 dollar-figure formatting, D1/D2 boilerplate/
   staleness) plus the human/LLM-judgement checklists (risk profile, insurance,
   estate, fees). *Gate:* every finding must actually be fixed in the draft —
   this step never edits the document itself, it only reports. **B4 will FLAG
   "cannot verify sums insured" — not silently pass — if step 2 (`inscalc`)
   was skipped or its results weren't passed through**, so a missing inscalc
   run is caught here even if it was missed earlier.
6. **[`soa-compliance-check`](soa-compliance-check/) `finalise.py`** — the
   last, mechanical step, only run once every finding from step 5 has been
   fixed. *Gate:* **refuses to run** (writes nothing) if the draft still
   carries any A-series, B4, or C1–C3 `FLAG` — `--override "<reason>"` bypasses
   it but the bypass is always logged in the report, never silent. Requires
   **LibreOffice installed on the production runtime** — without it, the
   render-based yellow-highlight/⚑ visual check is reported as an explicit
   `WARNING` (never a quiet skip), meaning that one check simply didn't run.
   Writes `<name>_FINAL.docx` beside the draft; the checked draft itself is
   never modified.

---

## Installing a skill on Brightly

> **See [`DEPLOY.md`](DEPLOY.md) for the full deploy procedure and the two traps
> that have bitten us — merging a PR does *not* deploy the skill, and a full
> `git pull` drags in every other change on `master`. Always verify on the device
> with an artefact (files present, tests pass), not a chat summary.**

Copy the skill directory into Brightly's skills path:

```bash
cp -r soatool/ ~/.openclaw/skills/soatool/
cp -r kycnote/ ~/.openclaw/skills/kycnote/
```

Install Python dependencies for that skill (see the skill's `requirements.txt`):

```bash
pip3 install -r ~/.openclaw/skills/soatool/requirements.txt
```

Reload Brightly:

```bash
openclaw gateway restart
```

Or send `/new` in the chat interface.

---

## Adding a new skill

1. Create a `feature/<skill-name>` branch from `master`
2. Add your skill in a `<skill-name>/` subdirectory containing at minimum a `SKILL.md`
3. Open a merge request to `release-develop` with full documentation
4. Await human review before merge to `master`

See [OpenClaw skill documentation](https://docs.openclaw.ai/tools/creating-skills) for the skill format specification.

---

## Branch structure

| Branch | Purpose |
|---|---|
| `master` | Stable, reviewed skills — deployed to Brightly |
| `release-develop` | Integration branch — merge target for feature PRs |
| `feature/<name>` | Development branch per skill or change |

---

Brightday Australia · ABN 45 674 252 905 · Internal Use Only

