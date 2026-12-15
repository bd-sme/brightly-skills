---
name: soa-compliance-check
description: >
  Pre-lodgement compliance QA for a Brightday / Banyan Securities Statement of
  Advice (SoA) before it goes to a reviewer or Responsible Manager. Use this
  WHENEVER someone asks to check, QA, review, "compliance check", sanity-check,
  or pre-vet an SoA, advice document, or Ongoing Fee Arrangement (OFA), and
  whenever an SoA (.docx/.pdf) is supplied — usually alongside a KYC / file note
  (.docx) and a fact-finder spreadsheet (.xlsx). Trigger it even for casual
  phrasing ("does this hang together?", "anything wrong with the insurance
  section?", "check this one"). The point is to let a paraplanner catch and fix
  their own errors first. It checks the SoA against the KYC/spreadsheet
  (faithfulness) AND against itself (internal consistency), and applies the
  advice-specific logic — risk profile vs recommended model, insurance needs and
  underwriting, SIS beneficiary eligibility, fees, and a catalogue of recurring
  template defects — that generic proofreading misses.

  Trigger on any of: "run the qacheck on [client name]", "qacheck [name]",
  "QA [name]'s SoA", "compliance check [name]", "check [name]'s advice",
  "pre-vet [name]'s SoA", "does [name]'s SoA hang together?". When a client
  name is given, automatically locate that client's SoA, KYC File Note, and
  Fact Finder — do not wait for the user to provide paths. Also the FINAL
  check before upload: "final check [name]", "qacheck final [name]", "check
  the final for [name]", "is [name]'s final ready to upload?".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
---

# SoA Compliance Check (Brightday / Banyan)

> **Advice documents are Calibri.** The checked and finalised SOA/ROA copies this skill saves are set entirely in Calibri (`shared/house_font.py`); any fix you make by hand must use Calibri too. A non-Calibri font in an SOA/ROA is a formatting defect.

A structured pre-lodgement QA pass over a finished Statement of Advice, tuned to
Brightday's advice process and document templates.

## What this skill is and is not

- It **flags issues for a human to amend**. It never approves advice and never
  substitutes for the adviser's or Responsible Manager's sign-off. Every output
  is "here is what to fix," not "this is compliant."
- It reasons **only from the documents provided** — the SoA plus its source of
  truth (KYC file note, fact-finder spreadsheet, and any quote). Never invent
  client facts. If the KYC and the SoA disagree, that disagreement is the
  finding.
- The logic is grounded in the best-interests / appropriate-advice framework
  (Corporations Act s961B best interests, s961G appropriate advice, s961J
  priority of the client's interests, plus SIS beneficiary rules and DBFO/FDS
  for ongoing fees). You do not need to cite sections in the output unless asked.
- Beyond the findings, it produces the committee-approved **QA Pre-Vet Report** — a
  matrix of the four advice gates (G1–G4) against three rising **standards layers**:
  **Legal Requirement** (the statutory floor), **Banyan Standards** (the licensee's
  controls above the law, per the Banyan Compliance Manual v2.5), and **The Brightday
  Way** (Brightday's scored best practice). The locked check set lives in
  `references/prevet_checks.json` (committee sign-off = source of truth). This is the
  structured record the Responsible Manager signs off before presentation (see step 7).

## Inputs

Brightday files usually arrive as a set of three:

1. **The SoA** — `<Name>_SoA_draft.docx` (sometimes `_final`). The document under review.
2. **The KYC / file note** — `<Name>_KYC_File_Note.docx`. The primary source of
   truth: agreed scope, risk profile, insurance instructions (including adviser
   overrides), estate intentions, fees, and any flags to confirm.
3. **The fact-finder spreadsheet** — `<Name>.xlsx`. Holds the needs-analysis
   inputs (sheet "Insurance Inputs"), risk-profile responses, and fact-find data.

If the KYC/spreadsheet is missing, say so and offer to proceed on
internal-consistency + template-defect checks only — you cannot verify
faithfulness to instructions without the source of truth.

## The two stages (paraplanning workflow)

1. **Draft check** — "qacheck [client]". Checks the SOA labelled **Draft** in the client's
   paraplanning folder (steps 0–7). Produces the Draft Checked report, a marked-up copy
   and the findings file in `Brightly/`. The original Draft is never changed.
2. The **paraplanner reads the report, applies the changes** in their own copy, and
   **re-saves it as FINAL** (e.g. `SOA_Final_<Client>_<date>.docx`) in the paraplanning
   folder.
3. **Final check** — "final check [client]" (also "qacheck final [client]", "check the
   final for [client]"). Checks the FINAL before it is uploaded (step 10): every draft
   finding fixed or justified, no QA notes / highlights / flags / review colouring left,
   no new problems introduced. Verdict: **READY TO UPLOAD** or **NOT READY** with the list
   of what is left. Only a READY FINAL goes to `Uploads/` — the paraplanner uploads it;
   this skill never moves, renames or edits it.

## Running in a paraplanner's own Claude (self-check)

This skill runs in two places: on **Brightly** (the shared agent, triggered from Teams) and
in a **paraplanner's own Claude** on their PC or Mac, so they can check their own work
before it goes to the adviser. The checks, grading, outputs and audit trail are identical;
only the plumbing differs. **You are in a paraplanner's Claude if
`/Users/<ops-host>/.openclaw/` does not exist** — then apply these substitutions to every
step below:

- **Running scripts.** Every `/Users/<ops-host>/.openclaw/workspace/skills/custom/<skill>/scripts/X.py`
  command means: run `X.py` from THIS skill's own `scripts/` folder (or the sibling skill's
  folder for `brightly-audit-dashboard`), with the same arguments —
  `python "<skill folder>/scripts/X.py" …` on Windows, `python3 …` on a Mac. Scripts need
  `pip install -r requirements.txt` (pypdf, openpyxl, python-docx) once.
- **Finding files.** `onedrive_find.py` and `scratch.py` are Brightly-only. Use your normal
  file tools instead. Client folders are in the synced SharePoint library, e.g.
  `…\Brightday Australia - Documents\Client Folders\{Current Clients,New Business Clients}\`
  on Windows or `~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/`
  on a Mac. Use a private temp folder for `--out` work files.
- **Which SoA to check.** If the paraplanner names, attaches or drags in a file, check
  **exactly that file** — a Draft gets the draft check (steps 0–7), a file labelled
  Final gets the Final check (step 10). Otherwise use the discovery rules in step 0 and
  confirm the file with them.
- **Skip the Brightly-only steps:** `skill_queue.py --begin/--end` (Step 0.5 and the end of
  each run) and the audit-dashboard refresh after step 6.5 (Brightly rebuilds it).
- **Still do the audit-trail steps.** Append the step 6.5 changelog entry exactly as on
  Brightly, with `"trigger": "paraplanner self-check — <their name>, own Claude"`, so the
  client's history shows every check, by whom, and what it found.
- **LibreOffice is optional.** `extract_advice_doc.py` finds it in its standard install
  folder; without it the scan still runs on the Word text but has no page numbers — cite
  section headings instead of pages in that case. The Pre-Vet PDF (step 7) is skipped if
  LibreOffice is missing; the HTML report is still produced.
- **Dispositions (step 8)** are agreed in this chat, not a Teams thread — same codes, same
  rule that the rationale must end up in the SOA, same changelog `resolve` call.
- **Outputs and safety rules are unchanged:** the marked-up copy and report go to the
  client's `Brightly/` folder named `SOA_Draft_Checked_…`, the paraplanner's own file is
  never edited or overwritten, and nothing is ever approved — it is "here is what to fix".

## Workflow

Run in this order.

### 0. File discovery (when triggered with a client name)

When the user says **"run the qacheck on [client name]"** (or any trigger
variant), locate the client's files automatically before doing anything else —
do not ask for paths first.

**Client folder** — search the Brightday Client Folders for a folder matching
the name. Clients sit under either `Current Clients/` or `New Business Clients/`
— search both, case-insensitive partial match on surname or first name.

```
/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/{Current Clients,New Business Clients}/<ClientName>/
```

- No folder matches → tell the user and ask for the path.
- Multiple folders match → list them and ask which client.

Then, inside the resolved client folder, find the three inputs:

1. **SoA — the one labelled Draft, from the paraplanning folder.** This is the
   draft-check stage (stage 1 of the paraplanning workflow — see "The two stages"
   below; a FINAL goes to the Final check in step 10 instead). Search in this order:
   1. **The client's paraplanning folder first** — where paraplanners work on the
      SOA. Its name varies: `Paraplanning`, `Paraplanning Research`, `Paraplaning`,
      `Paraplanner Research`, `Brightday Paraplanning Research`, etc. — match any
      direct subfolder of the client folder whose name contains `para` + `plan`
      (case-insensitive, typos included). Look for `SOA_Draft_*.docx`,
      `SOA Draft*.docx`, `Draft SOA*.docx` or any close variant labelled Draft.
   2. **`Brightly/` as fallback** — only if the paraplanning folder has no Draft.
      This is where `soatool` writes the auto-generated version, before the
      paraplanner has worked on it; say that is what you are checking.

   If more than one Draft is in the chosen folder, pick the most recent by date
   and say which one you used. Grab the matching `OFA_Draft_*.docx` from the same
   folder if present. **If the newest SOA in the paraplanning folder is labelled
   Final** (or the user says "final check"), they have already applied the
   draft-check fixes — run the **Final check (step 10)** on it, not this stage.
   `Uploads/` holds FINALs ready to go to the client: never draft-check a file there.
2. **KYC File Note** — `<Client Full Name> KYC File Note.docx` at the **root** of
   the client folder (where `kycnote` saves it).
3. **Fact Finder** — the `.xlsx` in the `Fact Finder/` subfolder.

Confirm the resolved SoA path with the user before proceeding if there is any
ambiguity (multiple drafts, no paraplanning or `Brightly/` folder, name collision).
If the KYC or Fact Finder is missing, proceed on internal-consistency +
template-defect checks only and say so.

### 0.5 Join the shared run queue

Before writing anything below (Step 6 writes into the client's Brightly
folder), join the cross-skill queue so this run doesn't collide with a
concurrent kycnote/inscalc/newsoatool/soatool/client-fee-comparison run on the
same machine:

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --begin soa-compliance-check
```

This blocks until it's this run's turn, printing an immediate "Brightly is
starting on this now" or a queue position + rough ETA — relay that line to the
user as-is. Keep the printed `TOKEN: ...` value — Step 7 needs it, once the
Draft-Checked set, changelog entry, and pre-vet report have all been written.
(Step 9 — Finalise — is a separate, later action with its own LibreOffice PDF
conversion; it joins the queue separately under its own token, since it's
typically run in a different session once every finding is actually fixed and
every Step 8 disposition resolved.)

### 1. Extract and page-map

```bash
# Use a PER-CLIENT scratch prefix — never a shared /tmp/soa. Two concurrent QA runs
# sharing one prefix would overwrite each other's extracted text and a report could be
# assembled from one client's SoA and another's KYC with no error. --out is required.
out="$(mktemp -d "${TMPDIR:-/tmp}/soacheck.XXXXXX")/soa"   # unique per run
python3 scripts/extract_advice_doc.py "<SoA.docx>" --kyc "<KYC.docx>" --xlsx "<Name.xlsx>" --out "$out"
```

This writes `${out}.pages.txt` (page-numbered to the document's own footer),
`${out}.md` (clean markdown), `${out}.kyc.md`, dumps the spreadsheet's
Insurance Inputs / Risk Profile sheets, and prints the automatic scan (step 2).
Use the same `$out` prefix for every reference below, and delete the scratch dir when
the QA run is complete. Always reference findings by the document's **footer page number**.

### 2. Read the automatic scan (mechanical errors)

Confirm what the scan surfaces:
- **Highlight/colour-flag scan (`[0]`, docx formatting)** — yellow highlight,
  red font colour, or a literal `{{`/`}}` inside any run of the *original
  .docx* (not just the PDF-rendered text). This is how `newsoatool`/`soatool`
  mark things "for adviser review" per the changelog, and a PDF-text-only scan
  misses it entirely (PDF extraction strips formatting and can split/merge
  characters across a brace pair). Read every hit in context — a hit is not
  automatically a defect (an intentional bold compliance warning can
  legitimately be highlighted), but an unresolved merge-field code or a
  flagged-and-never-fixed sentence is a finding at Critical severity.
- **Placeholders / merge fields** left unresolved: `{{...}}`, `[Any/Own]`,
  `[Any]`, `your -`, "once you have selected", `{{ClientQuote}}`, `TBD`, `XXX`.
  None may reach a client.
- **Contamination** — names, funds, family structures, or occupations that
  belong to another client (e.g. "Prime Super"/"Naomi and your two young
  children" in an unrelated file). Sweep the whole document.
- **Numeric inventory** — every dollar figure, sum insured, %, waiting/benefit
  period, age, date with its page, for reconciliation in step 4.

### 3. Establish ground truth

From the KYC + spreadsheet, write down for yourself: client + partner +
dependants (names, ages, dependency status, cohabitation); fund and balance;
income and occupation (and smoker/vaper/BMI/health disclosures); **agreed
scope** (in and out); **assessed risk profile AND any adviser override**;
**target sums insured / waiting + benefit periods**; premium-funding preference;
fee structure; beneficiary intention (who, what split, binding non-lapsing); and
any items flagged to confirm before implementation (member numbers, unallocated
amounts, opioid/health disclosures).

### 3.5 Read prior flags from the changelog

Before applying the checklists, read what earlier skills in this client's pipeline
already flagged — `[ClientFolder]/Brightly/changelog.json` is a shared, continuous
audit trail that `kycnote`, `inscalc`, `soatool`/`newsoatool` and
`client-fee-comparison` all append to as they generate:

```bash
# Quick one-screen overview (recommended first look)
python3 scripts/changelog.py summary --client-folder "<client_folder_root>"

# Full unresolved/deferred flags (use --format text for human-readable output)
python3 scripts/changelog.py read --client-folder "<client_folder_root>" \
    --unresolved-only --format text
```

`summary` gives you a one-screen view: last run per skill, total flags, open vs
resolved breakdown. Run it first for a quick health-check, then use `read
--unresolved-only` for the full detail. `--format text` renders flags in a readable
indented layout rather than raw JSON — easier to scan during a review.

This returns every flag across the pipeline still marked `unresolved` or `deferred` —
e.g. an AI-review contradiction the paraplanner hasn't actioned yet, or a fund still
missing from the features bank, or an integrity-gate CONFIRM that hasn't been
resolved. **Treat these as an extra checklist, not a replacement for your own
review**: for each one, verify specifically whether it was actually addressed in the
draft you're checking (a `deferred` AI-review flag should correspond to either a fix
in the document or the flag note still visible — if neither, that itself is a finding)
or whether it's still genuinely open (in which case surface it explicitly in your
report, at its original severity, so it isn't lost between skills). This step is
best-effort — if the changelog is missing or empty (e.g. this client's document
predates the changelog, or the pipeline was run before this feature existed), say so
and proceed with the checklist-only review as before.

### 4. Apply the checks

**Run the automated checks first (2026-09-01)** — mechanical, deterministic checks
that need no judgement call, so they run as code rather than relying on a human/LLM
reading every page:

```bash
python3 scripts/automated_checks.py "<SoA.docx>" --ofa "<OFA.docx>" \
    --xlsx "<Name.xlsx>" [--inscalc "<inscalc_results.json>"] [--fix] --out "$out.checks.json"
```

Covers (same severity model as the rest of this skill — critical/material/minor/info):
`A1` no unresolved `{{code}}`, bracket placeholder, `[FLAG:]` marker, or literal
`⚑ ADVISER:` text anywhere (body, headers, footers, table cells); `A2` every
(2-3-column, label/value-style) table cell is populated or an allowed token (N/A, Nil,
Not confirmed, Subject to quote) with a nearby note (also prints a "table
classification" INFO entry per table, so a misfire on a real SoA is visible in the
report without re-investigating from scratch); `B4` recommended sums insured match
inscalc's assessed figures everywhere they're stated — **SKIPs only when the SoA has
no insurance recommendation section at all**; if the section exists but no inscalc
results were supplied, it **FLAGs "cannot verify sums insured"** rather than passing
silently, since a production draft with a missing inscalc run must not pass unnoticed;
`C1` the SOA's ongoing fee equals
the OFA's annual/monthly figures (uses `--xlsx` for ground truth when given —
newsoatool's own `read_fact_finder()` computation — falling back to a weaker
keyword-proximity heuristic otherwise); `C3` every commission dollar figure equals its
stated % of the premium (or, for the Licensee/Brightday split rows, of the commission
total directly above it in the same column); `C5` one risk-profile term used
consistently for the client's own assessed/recommended profile, present in a table;
`C7` every dollar figure matches the standard `$#,###.##` format — `--fix` corrects a
malformed one in place when the intended figure is unambiguous from another occurrence
elsewhere in the document, else FLAGs it; `D1` a seeded boilerplate-contradiction list
(a trigger phrase present with its contradicting sentence also present — e.g.
"Ongoing Cost Incl. Performance Fees" vs a "no performance fee" sentence, or "more
cost-effective" vs a stated higher total cost); `D2` any cited PDS/index date older
than 24 months; `E1` the shared advice wording from `shared/advice_blocks.json` is present (SOA:
accuracy warning, six disclaimers with a numeric currency period, exactly one Further Advice and
Service variant, and the Authority to Proceed choice, variation acknowledgement and privacy consent;
ROA: supplements previous advice, circumstances and costs statements, cooling-off, disclaimers).
Editing the wording file updates this check. `E2` an SOA that recommends a Pearl model (Lite, X or Plus) carries the
one-page Pearl Performance Fee insert (heading, how the fee is calculated, when it is paid — wording in
`shared/pearl_performance_fee.json`); a missing insert is a material FLAG.
`E3` an SOA recommending a **partial rollover** says where the client's employer SG contributions go (default: they keep
going to the retained fund, which keeps its insurance in place: the "Contributions and your retained … account" paragraph, or
equivalent wording). An "opt in to your insurance" line alone does not count. A missing statement is a material FLAG.

`E4` the Pearl models are named only Pearl Lite, Pearl X and Pearl Plus — any "SAA"/"DAA" label in the document's text
(e.g. "Pearl X (DAA) High Growth", "Pearl Lite (SAA)") is a material FLAG with the corrected name (Pearl X (SAA) = Pearl Lite,
Pearl X (DAA) = Pearl X). The embedded Pearl fact-sheet image is Pearl's own document and isn't checked.
Feed its findings into step 5 the same way as everything else below — `severity`
maps directly, `status` (`PASS`/`FLAG`/`FIXED`/`WOULD_FIX`/`SKIP`) tells you whether
it needs a fix suggestion or is just informational.

**Then the recurring template defects** — they appear in nearly every Brightday SoA:

- `references/known-template-defects.md` — the "check these every time" list
  (allocation variance beyond the ±12% tolerance, Rec 4 numbering mismatch,
  `[Any/Own]` / "once you have selected" placeholders, the "selected through our
  needs analysis calculator" life misattribution, "Child-raising costs" for
  childless clients, leftover "& Trauma" heading fragments, "exceeds your current
  Life cover" wording, scope-out clauses that assert declines not in the file).

Then the domain checklists:

- `references/risk-profile-and-scope-checks.md` — assessed profile vs recommended
  model (note: **High Growth and High Conviction are the same profile — never flag
  that as a mismatch**; only a genuine mismatch to a *different* tier counts),
  allocation vs model vs tolerance, scope integrity, KYC↔SoA faithfulness,
  internal consistency.
- `references/insurance-checks.md` — sum insured vs the client's stated target
  AND the needs analysis, over-/under-insurance by dependant status, the IP↔TPD
  interaction, linked Life/TPD and honest rationale, health disclosures &
  underwriting (smoker/vaper/BMI/pre-existing conditions), replacement of
  auto-accept cover, no-trauma/no-IP scope, feature score vs premium.
- `references/estate-checks.md` — the **SIS dependant eligibility** decision tree
  (who can receive a binding nomination), the LPR + will route, de facto
  cohabitation, children and adult-child tax, split percentages, binding
  non-lapsing, and the recurring placeholders/terminology.
- `references/fees-and-affordability-checks.md` — the 3.3%/$4,950 cap logic,
  ongoing 1.1%, all-in cost vs value, and the affordability test (premium + fees
  vs net contributions vs balance) — especially where the client is
  unemployed/redundant or has no contributions.

For how to phrase fixes, load `references/suggesting-fixes.md` (the fix doctrine) and `references/fix-library.md` (house-standard replacement wording).

For calibration, `references/brightday-context.md` explains the products
(Pearl X / Plus / Lite, DASH, MDA vs non-MDA, the risk tiers, needs-analysis
methods, fee structure) and `references/worked-examples.md` gives anonymised
real defects.
Its "what is INTENDED (do not flag)" list overrides general compliance habits —
e.g. there is **no adviser signature** on Brightday advice documents by design, so a
missing adviser signature is never a finding.

### 5. Triage, suggest fixes, and report

Grade every finding and use `assets/findings-report-template.md`:

- **Critical** — must fix before it goes to the client or reviewer: client-harm,
  wrong-client data, unresolved placeholders, recommendations that contradict the
  KYC instruction or the needs analysis, invalid beneficiary nominations,
  best-interests failures, or advice that defeats the client's primary stated goal.
- **Material** — should fix: misstated rationale, internal inconsistencies a
  reviewer will bounce, thin best-interests justification, misleading framing.
- **Minor** — tidy-ups: typos, `$1` rounding, duplicate headings, wording nits.

**For every finding, suggest a fix.** Read `references/suggesting-fixes.md` for
the doctrine and `references/fix-library.md` for house-standard replacement
wording. Attach a **Fix** to each finding, labelled by type so the reader knows
how much scrutiny it needs: **[safe to apply]** (deterministic — give the exact
corrected text/number), **[confirm value]** (give the value and name its
source), **[reword]** (give replacement prose, usually from the fix library),
**[adviser decision]** (present 2–3 options + the test to meet — never pick for
them), or **[confirm with client/adviser]** (state exactly what input is needed).

Brightly **suggests**; a human reviews and applies (ideally as a tracked change).
Never edit the live document, never approve advice, and never invent a client
fact to fill a fix — if the value isn't in the file, the fix is "confirm/obtain
it."

Lead with the single most serious issue. Give each finding a **page reference**,
quote the offending text briefly, say what's wrong, then the **Fix**. Close with
a consolidated **Suggested edits (for review)** worklist and a short
paraplanner-ready "please fix" note (both in the template).

### 6. Write the outputs to the client's Brightly folder

Both outputs always go into the **`Brightly/` folder** (regardless of where the
draft was found — the annotated copy and report always land in `Brightly/`),
named as a **"Draft Checked"** set. **Never touch the original SoA Draft, and
never write a FINAL SoA** — producing the FINAL is the paraplanner/adviser's job
after they review these outputs. Use `<YYYYMMDD>` = today.

1. **Marked-up copy of the SoA** — `SOA_Draft_Checked_<Client>_<YYYYMMDD>.docx`.
   Write the findings to a JSON file (one object per finding: `search_text` = a
   verbatim phrase from the offending paragraph, `tier`, `label`, `page`,
   `issue`, `fix`), then run:

   **Save that findings JSON in the client's `Brightly/` folder** as
   `SOA_Draft_Checked_Findings_<Client>_<YYYYMMDD>.json` (not a temp folder) — the
   Final check (step 10) reads it to confirm each flagged passage was actually changed.

   ```bash
   python3 scripts/annotate_soa.py "<original SOA_Draft.docx>" \
       --findings "<client>/Brightly/SOA_Draft_Checked_Findings_<Client>_<YYYYMMDD>.json" \
       --out "<client>/Brightly/SOA_Draft_Checked_<Client>_<YYYYMMDD>.docx" \
       --client "<Client Name>"
   ```

   This copies the draft, highlights each flagged paragraph, and inserts a
   colour-coded "⚑ Brightly QA" note above it (Critical red / Material yellow /
   Minor green) — it refuses to overwrite the original or to write a file named
   "FINAL". Any finding whose `search_text` doesn't anchor is reported as
   unmatched — keep those in the report so nothing is lost.

2. **Findings report** — `SOA_Draft_Checked_Report_<Client>_<YYYYMMDD>.md`, the
   full prioritised report from `assets/findings-report-template.md`
   (verdict, findings by tier with fixes, the Suggested-edits worklist, and the
   paraplanner "please fix" note). If `pandoc` is available, also render a
   `.docx` alongside it for a paraplanner who prefers Word.

Finish by telling the user both output paths and reminding them the original
draft is unchanged and the FINAL is theirs to save: apply the fixes, save it as
FINAL in the paraplanning folder, then ask for the **Final check** ("final check
[client]") before uploading it.

### 6.5 Write findings back to the changelog

This is the other half of the shared audit trail: every finding from this review
becomes a flag in `[ClientFolder]/Brightly/changelog.json`, so the client's full
history — every generation-time flag from every skill AND every compliance finding —
lives in one place. Write a JSON file and append it:

```bash
python3 scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/soacheck_changelog_entry.json"
```

After the findings are logged, refresh the book-wide audit dashboard. This is
read-only over the client folders and **must never block** — on any error, warn and
continue; it is not part of the QA result:

```bash
AUDIT_DIR=~/.openclaw/workspace/skills/brightly-audit-dashboard
python3 "$AUDIT_DIR/scripts/aggregate.py" \
  --onedrive-root "$HOME/Library/CloudStorage/OneDrive-brightday" \
  --out "$AUDIT_DIR/docs/audit-state.json" \
&& python3 "$AUDIT_DIR/scripts/render.py" \
  --state "$AUDIT_DIR/docs/audit-state.json" \
  --template "$AUDIT_DIR/audit-dashboard-template.html" \
  --out "/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/Caillin/Brightly Audit Trail.html" \
  --fallback "$AUDIT_DIR/docs" \
|| echo "audit dashboard refresh skipped (non-fatal): $?"
```

(If `finalise.py` runs later in step 9, the refresh may instead be attached there,
so the dashboard reflects the finalised file. Attach it in ONE place only.)

Map every finding from Step 5 to a `flags` entry: Critical → `"severity": "critical"`,
Material → `"severity": "material"`, Minor → `"severity": "minor"`. `resolution` is
always `"unresolved"` and `resolved_by` is always `"unresolved"` — this skill only
finds and reports, it never fixes the document itself, so nothing it produces is
"applied" yet. Use `field` for the general area (e.g. `"risk_profile_allocation"`,
`"insurance_sum_insured"`) and `issue` for the one-line finding text from the report.
`skill` is `"soa-compliance-check"`, `trigger` is however this run was invoked, and
`outputs` are the two paths from Step 6. If the review found nothing at all
(`"✅ Fact finder looks complete"`-equivalent — no findings of any tier), `flags` is
`[]`, still worth logging so the changelog shows a clean QA pass happened.

### 7. Produce the QA Pre-Vet Report (gates × standards layers)

Alongside the findings, produce the committee-approved **QA Pre-Vet Report** — the
structured record of every check Brightly runs, arranged as a matrix of the four
advice **gates** (G1–G4) against the three rising **standards layers**: **Legal
Requirement** (statutory floor), **Banyan Standards** (licensee controls above the
law, per the Banyan Compliance Manual v2.5) and **The Brightday Way** (scored best
practice).

The locked check set is `references/prevet_checks.json` — the committee sign-off is
the **source of truth** (46 enabled checks; AML/CTF, TFN and special-needs
accommodations are defined but disabled, and each layer holds a check only where it
lifts the bar above the layer below — no duplication). **Do not add, rename or
re-layer checks here** — propose changes to the compliance committee. To regenerate
the schema after a committee change, edit and run `scripts/gen_schema.py`.

Build a results file, then render:

1. For **each enabled check**, decide a result from your analysis:
   - **PASS** — met, with evidence on file.
   - **QUERY** — a *Material* finding; remediate before presenting.
   - **FAIL** — a *Critical* finding (client harm, wrong-client data, unresolved
     placeholder, contradiction of the KYC/needs analysis, invalid nomination,
     best-interests failure). Any FAIL makes its gate and the overall result FAIL.
   - **CONFIRMED** — for the `auto` checks (soatool controls: fees in $, s947B–D
     content/replacement, commission within LIF caps, PDS/TMD, insurance needs
     analysis) once soatool's output confirms them.
   - **N/A** — genuinely not applicable (say why in the note).
   Map triage straight across: Critical → FAIL, Material → QUERY, none → PASS.
2. Record the **evidence file** for each check — the SharePoint file relied upon
   (path or link). If it isn't on file, leave it blank; the report prints
   "not linked — flag for upload."
3. Set the **per-gate confirmation date** (today, dd/mm/yyyy) once that gate is done.
4. Set the **overall result**: FAIL if any enabled check FAILs; else QUERY if any
   QUERYs; else PASS. (On a re-check after adviser/RM responses, the builder derives a
   disposition-adjusted "effective" result from the responses — see Step 8 — so set
   `overall` from the raw results here and let the dispositions do the rest.)
5. Write the results JSON (structure documented at the top of
   `scripts/build_prevet_report.py`) to `/tmp/prevet_results.json`, then:

   ```bash
   python3 scripts/build_prevet_report.py \
       --results /tmp/prevet_results.json \
       --out "<client>/Compliance/QA_PreVet_<Client>_<YYYYMMDD>.html"
   ```

   This writes a self-contained, brand-styled HTML report (summary matrix, plus
   per-gate/per-layer cards with a result badge, reference, evidence link and any
   note, an overall banner and a Responsible Manager sign-off block). If
   `libreoffice`/`soffice` is available, also render a PDF for circulation:

   ```bash
   soffice --headless --convert-to pdf --outdir "<client>/Compliance/" \
       "<client>/Compliance/QA_PreVet_<Client>_<YYYYMMDD>.html"
   ```

The pre-vet report goes in the client's **`Compliance/`** subfolder (create it if
absent) — separate from the "Draft Checked" set in `Brightly/`. It never approves
advice; it records the checks and their status for the Responsible Manager, who
signs off before presentation.

**Release the run-queue slot from Step 0.5 now, before Step 8.** Always release
it here — success or failure — an un-released slot wedges the queue for every
other skill on the machine. Step 8 below is a human-paced back-and-forth (an
adviser/RM can take hours or days to reply) — it must never hold this slot,
which is exactly why it's released here rather than after Step 8.

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --end "<token from Step 0.5>"
```

### 8. Adviser & RM responses — the disposition loop (clearing or disputing a finding)

A QUERY/FAIL is not the end of the exchange. The paraplanner/adviser replies **in the
same Teams thread**, **citing the gate code** (e.g. "G4.7") and **one of three response
types**. This is how a finding is cleared or disputed — never by persuading Brightly in
chat, because the SOA must stand on its own for the real reviewer and the LLM readers on
the compliance/client side (see memory: *Brightly SOAs have LLM readers*).

**The three response types and what Brightly does:**

1. **fix** — a *fact* error. The adviser has corrected the SOA or a source file (KYC /
   conversation notes / needs calc). **Re-read the changed file and re-verify that
   specific check.** If it now holds → disposition `fixed` (record what changed in
   `detail`, and the file in `evidence`). If it still doesn't → keep it open with why.
2. **justify** — a *judgement* QUERY ("adviser to justify the calculation/decision").
   The rationale must be **in the SOA**, not just said in Teams. **Confirm the SOA now
   carries it.** If yes → `justified` (`detail` = where it lives). If the justification
   is only in the chat, tell the adviser it must go in the document — do not mark it
   justified.
3. **dispute** — the adviser believes the finding itself is wrong/miscalibrated. This is
   an **RM decision**, not the paraplanner's and not Brightly's. Two outcomes:
   - `waived` — the RM agrees it's a genuine mis-fire for this SOA. Record **who, when,
     and why** (`by`, `date`, `response`, `detail`). If it's a recurring calibration
     issue, also raise a **skill-fix** (`skill_fix`) and propose the reference/skill
     change (as was done for High Conviction) so it doesn't recur.
   - `upheld` — the finding stands. Record the rule it rests on (`detail`, e.g. the
     Banyan pre-vet standard or the legal gate). It keeps blocking.

**Hard rule — a FAIL cannot be argued away.** A Critical / legal-gate FAIL (anti-hawking,
invalid SIS nomination, LIF-cap breach, wrong-client data, unresolved placeholder,
best-interests failure) is cleared **only by `fixed`**. `justified`/`waived` on a FAIL is
invalid — the report flags it and it keeps blocking. Disposition of a QUERY is the only
place `justified`/`waived` apply.

**Record it, then re-render.** Add a `disposition` block to that check in the results
JSON (structure at the top of `scripts/build_prevet_report.py`) and re-run the builder.
The report then shows a per-finding disposition chip + the response line, a **response
ledger** ("N raised → x fixed · y justified · z waived · … open"), and a
**disposition-adjusted "effective" result** in the banner. **Sign-off releases only when
the effective result is PASS** — i.e. every raised item is fixed, justified, or waived,
with none open or upheld and no unfixed FAIL.

**Mirror every disposition to the changelog** (the durable audit trail — Banyan pre-vet
s14.7) using the existing helper, so the client's history ties the finding to its
resolution:

```bash
python3 scripts/changelog.py resolve --client-folder "<path>" \
    --entry-id <soa-compliance-check entry_id> --flag-index <n> \
    --resolution <applied|not_applicable|unresolved> \
    --resolved-by adviser_review \
    --detail "G4.7 justified — rationale added at SOA p6 (Thomas, 07/09/2026)"
```

Map disposition → changelog resolution: `fixed`/`justified` → `applied`; `waived` →
`not_applicable`; `upheld`/`open` → `unresolved` (stays live). Keep the disposition's
`detail` identical in both places.

### 9. Finalise (once every finding from step 5 has actually been fixed, all raised dispositions resolved)

> In the paraplanning workflow the paraplanner applies the fixes and saves the FINAL
> **themselves** — then run the **Final check (step 10)** on their FINAL, not this step.
> Use `finalise.py` only when someone explicitly asks Brightly to produce the `_FINAL`
> copy from a corrected draft.


This step is typically run in a separate session, well after Steps 0-8 — join
the queue fresh rather than reusing the earlier token (already released above):

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --begin soa-compliance-check
```

Once the paraplanner/adviser has applied the fixes from the "Draft Checked" set and
produced a corrected draft, `scripts/finalise.py` turns it into the client-ready
file — it is a mechanical last step, not another QA pass, and it never invents or
waives a fix itself:

```bash
python3 scripts/finalise.py "<corrected SOA_Draft.docx>" --ofa "<OFA.docx>" \
    --xlsx "<Name.xlsx>" [--inscalc "<inscalc_results.json>"] \
    [--strip-highlights] [--override "<reason>"] --out "$out.finalise.json"
```

- **Refuses to run** if the draft still carries any A-series, B4, or C1–C3 `FLAG`
  (re-running `automated_checks.py` itself first) — these are exactly the checks
  that catch something a client should never see. `--override "<reason>"` bypasses
  the gate, but the bypass and its reason are always logged in the output report,
  never silent.
- Removes every `w:color w:val="FF0000"` element from the document, headers, and
  footers (soatool's own marker for an unresolved/flagged run) and drops any
  `w:rPr` left empty by that removal — it **unsets** the colour rather than
  recolouring it, so a still-wrong figure can never end up hidden behind
  normal-looking text; the refuse-to-run gate above is what actually stops that.
- Leaves every C05000 (dark-orange) adviser-note paragraph untouched — deliberate
  build-time reminders, not client-facing errors — but lists them in the report.
- `--strip-highlights` removes yellow **run-level** highlighting only. By design it
  leaves alone — and reports separately, under `yellow_highlights_left_alone` — a
  table/cell shading (`w:shd`, a layout element, not a flag) and a **paragraph-mark**
  highlight (a `w:highlight` on the paragraph's own end-of-paragraph mark, not on any
  visible text). Neither is a flag, so neither should be stripped.
- Re-validates the finalised copy against `automated_checks.py` again
  (`post_finalise_validation` in the report) and renders it to PDF **when LibreOffice
  is available**.
  **Production runtime requirement:** `finalise.py` needs `libreoffice`/`soffice`
  installed to do this render-based check (the page count, and any page whose
  extracted text still contains "⚑"). Without it — or without `pypdf` to read the
  rendered PDF back — the report's `render_check` is `{"status": "SKIPPED",
  "severity": "WARNING", ...}`, and the CLI also prints the warning to stderr. This
  is never a silent skip: if LibreOffice isn't installed on the machine running
  `finalise`, the yellow/⚑ visual check simply never happens, and that must be
  visible in the report every time, not just inferred from an absent field.
- Writes `<name>_FINAL.docx` beside the draft. **The original draft is never opened
  for writing** — only the separate `_FINAL` copy is produced.

**Release this step's own run-queue slot now** (the token from the `--begin` at
the start of Step 9, not the one from Step 0.5 — that one was already released):

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --end "<token from Step 9's --begin>"
```

### 10. Final check (the paraplanner's FINAL, before it is uploaded)

Trigger: **"final check [client]"**, "qacheck final [client]", "check the final for
[client]" — or a qacheck where the newest SOA in the paraplanning folder is labelled
**Final**. This is stage 3 of "The two stages" above. Join the queue as in Step 0.5
(Brightly only) and release it at the end.

1. **Find the files.** The FINAL = newest SOA labelled Final in the client's
   paraplanning folder (step 0's folder rules). If it is not there but one is in
   `Uploads/`, say so — it may already have been uploaded unchecked — and check that one.
   Also find: the Draft the draft check ran on (paraplanning folder), the draft findings
   file `Brightly/SOA_Draft_Checked_Findings_<Client>_*.json` (newest), the OFA, the Fact
   Finder, and `Brightly/<Client Full Name>_inscalc.json` if the client has insurance advice.
   No draft check on record → say so, run the Final check anyway, and treat it as a full QA.
2. **Run the mechanical final check** (read-only — it never modifies the FINAL):

   ```bash
   python3 scripts/final_check.py "<SOA_Final.docx>" \
       --client-folder "<client_folder_root>" --draft "<SOA_Draft.docx>" \
       --draft-findings "<client>/Brightly/SOA_Draft_Checked_Findings_<Client>_<date>.json" \
       --ofa "<OFA.docx>" --xlsx "<Fact Finder.xlsx>" --inscalc "<…_inscalc.json>" \
       --out "<scratch dir>/final_check.json"
   ```

   It reports **blockers**: QA notes / the DRAFT CHECKED banner / ⚑ adviser notes,
   `[FLAG:]` markers, `{{codes}}`, `[adviser to …]` prompts, QA highlights and review
   colouring left on the text (the template's deliberate yellow "IMPORTANT REPLACEMENT
   INFORMATION" warning is allowed), tracked changes, Word comments, gated automated-check
   FLAGs, and draft findings whose flagged text is **unchanged from the Draft**. And
   **warnings**: other automated FLAGs, non-Calibri text, a file not labelled Final.
3. **Re-read the FINAL** with steps 1–5 (extract, scan, ground truth, checks). Two jobs:
   - for every earlier finding marked "text changed", confirm the **fix is right** (not
     just different) — e.g. the corrected sum insured now matches inscalc;
   - catch anything **new** introduced while editing (a broken table, a figure changed in
     one place but not another, a deleted disclosure).
   A finding the adviser **justified or waived** (step 8, recorded in the changelog or
   this chat) is not a blocker — list it as "justified".
4. **Verdict** — **READY TO UPLOAD** only when there are no blockers, no unresolved
   Critical/Material finding (old or new), and nothing the re-read found that needs
   fixing. Otherwise **NOT READY**, with a short numbered list of exactly what to fix.
5. **Write** `SOA_Final_Check_Report_<Client>_<YYYYMMDD>.md` to the client's `Brightly/`
   folder: verdict at the top, then blockers, each earlier finding with its status
   (fixed ✔ / justified / NOT fixed ✗), new findings, warnings. Do **not** write a marked-up
   copy of the FINAL and never edit, rename, move or upload it.
6. **Changelog** — append an entry with `"trigger": "final check — <file name>"`, a flag per
   blocker / new finding, and `notes` = the verdict. For each earlier draft-check flag
   confirmed fixed, `changelog.py resolve … --resolution applied --resolved-by
   paraplanner_instruction --detail "Confirmed fixed in <FINAL file name>"`.
7. Tell the user the verdict in one line, the report path, and — if READY — that they can
   now upload it; if NOT READY — the list of what to fix, then run the Final check again.

## Output style

Prioritised, specific, page-referenced, and **each finding carries a suggested
fix**. Distinguish *fact* errors (figure disagrees with the KYC) from *judgement*
flags (justification looks thin) — the fix for the former is a value/text, the
fix for the latter is options + the test to meet. Note what the SoA got **right**
briefly, so the paraplanner knows what not to touch. Never soften a client-harm
or wrong-client finding, and never present an [adviser decision] or [confirm]
item as if it were a mechanical edit.

## Environment notes

`scripts/extract_advice_doc.py` expects a Unix-like environment with
`libreoffice`/`soffice` (docx→pdf), `pandoc` (docx→markdown), Python with
`pypdf` and `openpyxl`. It degrades gracefully. If LibreOffice's headless
conversion fails on the first call, it retries with an isolated user profile
(`-env:UserInstallation`), which resolves the common lock/profile error.

`scripts/finalise.py` has the same `libreoffice`/`soffice` + `pypdf` dependency
for its render-based yellow-highlight/⚑ check — **this is a real production
requirement, not optional tooling**: without LibreOffice on the machine running
`finalise`, that one check never runs, and the tool surfaces this as an explicit
`render_check` WARNING in every report rather than a silent gap. Everything else
`finalise.py` does (the refuse-to-run gate, FF0000/highlight stripping,
re-validation, writing `_FINAL.docx`) works without LibreOffice.
