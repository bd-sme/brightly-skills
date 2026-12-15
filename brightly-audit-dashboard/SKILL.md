---
name: brightly-audit-dashboard
description: >
  Book-wide audit trail for Brightly skill runs. Reads every client's
  [ClientFolder]/Brightly/changelog.json (the per-run log that kycnote, inscalc,
  soatool/newsoatool, client-fee-comparison, soa-compliance-check and
  super-insurance-tracker each append to) and rolls the whole book into ONE
  self-audited dashboard: who ran what skill on which client, every flag raised,
  how it was resolved and by whom, plus a self-audit of the logging itself
  (missing/empty/corrupt logs, failed or partial runs, stale unresolved flags,
  SOAs generated but never QA'd, and systemic issues recurring across clients).
  Read-only over client folders — it changes nothing except its own state file
  and the dashboard HTML. Trigger on: "update the audit dashboard",
  "show the audit trail", "who ran what this week", "audit the changelogs",
  "any logging gaps?". Also runs automatically as the non-blocking last step of
  the SOA pipeline (after soa-compliance-check / finalise).
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
---

# Brightly Audit Dashboard

A book-wide, self-auditing view over the per-client run logs that every
client-facing Brightly skill already writes. It **aggregates**, **self-audits**,
and **renders** — it never fixes anything and never writes to a client's log.

## What this skill is and is not

- It is the **aggregation + audit layer** on top of the existing per-client
  `changelog.json` files. Those logs already exist and are already appended to by
  each skill's `changelog.py`. This skill does not create the run logging — it
  reads it, rolls it up, and checks it for holes.
- It is **read-only** with respect to client folders. The only things it writes
  are its own `docs/audit-state.json` (the versioned aggregate) and the dashboard
  HTML in the Admin folder. It never resolves a flag (use
  `changelog.py resolve` for that), never edits a changelog, never touches a
  document.
- It **flags gaps for a human** — a failed run, an SOA generated but not QA'd, a
  stale unresolved flag. It never fixes them and never blocks a pipeline.

## Trigger

- On command: "update the audit dashboard" / "show the audit trail" / "who ran
  what this week" / "audit the changelogs" / "any logging gaps?"
- **Automatically, as the last step of the SOA pipeline** — after
  `soa-compliance-check` writes its findings back to the changelog (its step 6.5)
  and/or after `finalise.py`. This is a read-only, non-blocking refresh: a
  failure here must NEVER block finalise or lodgement. If it errors, log the error
  and carry on.

## Paths (configuration)

- **CLIENT ROOTS** — the folders whose immediate children are client folders. The
  canonical library is `Brightday Australia - Client Folders`, with two tiers (see
  *Client library path* below):
  - `~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/Current Clients`
  - `~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/New Business Clients`

  Pass `--onedrive-root "<base>"` to expand both tiers (the `…Documents/Client
  Folders` spelling is also tried as a harmless fallback), or one/more explicit
  `--client-root "<dir>"`.
- **STATE_FILE**: `docs/audit-state.json` in the repo (versioned; the machine-
  readable audit aggregate).
- **DASHBOARD_DIR**: the `Admin ( Do Not Touch )/Caillin/` folder, which lives in
  the **`Brightday Australia - Documents`** library (the site's Shared Documents),
  NOT under the OneDrive root and NOT in the `Client Folders` library. On the
  Brightly host that resolves to
  `~/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/Caillin/`
  (the same Admin folder the improvement dashboard lives in). Quote it always — it
  contains spaces and parentheses. Prefer language-level file APIs over shell
  interpolation. If unsure of the exact mount, resolve it at run time:
  `find "$HOME/Library/CloudStorage" -type d -path "*Admin ( Do Not Touch )/Caillin"`.
- **DASHBOARD_FILE**: `Brightly Audit Trail.html`
- **TEMPLATE**: `audit-dashboard-template.html` in this skill folder.

Path rules:
- If DASHBOARD_DIR is unreachable (not synced / no mount), do NOT fail. `render.py`
  writes the dashboard to `docs/` instead and says so. State the fallback
  explicitly to the user.
- Never write anything else into DASHBOARD_DIR. One file only.
- Never write into any client folder. Not even the `Brightly/` subfolder.

## How to run

Two steps. Aggregate, then render.

```bash
# 1. Aggregate every client's changelog into the state file.
#    On the live host, prefer --onedrive-root so both tiers + both spellings are tried:
python3 scripts/aggregate.py \
  --onedrive-root "$HOME/Library/CloudStorage/OneDrive-brightday" \
  --stale-days 14 \
  --out docs/audit-state.json

# 2. Render the dashboard into the Admin Caillin folder (falls back to docs/).
python3 scripts/render.py \
  --state docs/audit-state.json \
  --template audit-dashboard-template.html \
  --out "/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/Caillin/Brightly Audit Trail.html" \
  --fallback docs
```

`aggregate.py` prints a one-line summary (roots resolved, clients, runs, flags,
gaps). `render.py` prints where the HTML landed (Admin folder or fallback).

## What the aggregator produces

`aggregate.py` walks each client folder, reads `Brightly/changelog.json`, and
builds `audit-state.json` with:

- **runs** — every logged run, newest first: client, skill, trigger (the "who ran
  what" phrase), status, timestamp, output/flag counts, notes.
- **findings** — flags rolled up and de-duplicated by (client, skill, field,
  issue). Each carries severity, the latest resolution + who resolved it,
  occurrences, first/last seen, age, and a derived status:
  - `RESOLVED` — resolution is `applied` or `not_applicable`.
  - `ESCALATED` — a critical flag still open.
  - `RECURRING` — seen 2+ times for the same client.
  - `OPEN` — everything else still open.
  Attribution follows `resolved_by`: `auto` → **Brightly** (pipeline fixed it),
  `paraplanner_instruction` / `adviser_review` → **Staff**, otherwise
  **Unattributed**.
- **skills** — per-skill totals: runs, outcomes, flags, open flags, last run.
- **gaps** — the self-audit (see next section).
- **trend** — open flags per day, for the sparkline.

## Self-audit (the "did every skill actually log?" check)

"Runs every time any other skill runs" is a contract, not something a harness
enforces here — each skill logs *itself* via its `changelog.py` append step. So
this skill checks the logging for holes and surfaces them as **gaps**:

- `corrupt-log` — a client's `changelog.json` is unreadable/malformed.
- `quarantined-log` — a `changelog.json.corrupt-*` sibling exists (a prior
  corruption `changelog.py` quarantined; history preserved, but worth a look).
- `run-failed` / `run-partial` / `run-stopped` — a run that did not complete.
- `not-qa-checked` — `soatool`/`newsoatool` logged an SOA for a client but
  `soa-compliance-check` has no logged run for them.
- `stale-flag` — an `unresolved`/`deferred` flag older than `--stale-days`.
- `systemic` — the same issue recurring across 2+ distinct clients (a likely
  template/pipeline root cause → candidate for the improvement backlog).
- `no-roots` — no client-folder root resolved on this machine.

Gaps are advisory. This skill never fixes them.

## Client library path

The shipped client-facing skills all resolve clients under
`Brightday Australia - Client Folders/{Current Clients,New Business Clients}/` —
that is canonical. (`super-insurance-tracker` uses a `…Documents/Client Folders`
variant, but it is a personal skill and out of scope for this audit.) The
aggregator scans both tiers under the canonical library, keeps the `Documents`
spelling only as a harmless fallback, and records which roots actually resolved. A
non-existent root is skipped, never a crash; if none resolve it emits a `no-roots`
gap telling you to pass `--onedrive-root` / `--client-root`.

## One-off: find orphaned logs (`scripts/find_orphans.py`)

A pre-guard bug in `client-fee-comparison` passed the literal `[ClientFolder]` to
`changelog.py`, which created a `[ClientFolder]/Brightly/changelog.json` under
whatever directory the skill ran in — real run history stranded where no client
and no aggregator will find it. `changelog.py` now rejects such paths, but any
log already written that way still sits out there. Run this once to find it:

```bash
python3 scripts/find_orphans.py \
  --onedrive-root "$HOME/Library/CloudStorage/OneDrive-brightday" \
  --out docs/orphans.json
```

It walks the OneDrive base and the OpenClaw skills workspace for every
`Brightly/changelog.json` whose client folder is **not** an immediate child of a
recognised client root, and classifies each as `placeholder-junk` (a path with a
literal `[ClientFolder]`/`<…>` component) or `orphan` (a log somewhere it should
not be). For each it prints where it physically sits, how many entries it holds,
which skills/triggers appear inside, and the latest timestamp — so you can see
what history is stranded and which client it belonged to. Exit code is 1 when any
stray log is found (usable as a check), 0 when clean.

**Read-only. It never moves or deletes anything** — moving a stranded log into the
correct client's `Brightly/` folder, and removing the empty stray directory, is a
human step. (Deleting data is out of scope for Brightly by policy.)

## Relationship to the improvement dashboard

Different scope, complementary:
- **`brightly-improvement-dashboard`** tracks the **dev workstream backlog** —
  errors and fixes in the *skills/pipeline*, from workstream changelogs in
  `docs/changelogs/`. About the software.
- **`brightly-audit-dashboard`** (this skill) tracks **client skill-runs** — who
  ran what on which client, and the flags raised/resolved on client files. About
  the operational/compliance trail.
  A `systemic` gap here is exactly the kind of thing that becomes an item there.

## Run report (printed to the user, not saved)

Keep it under ~20 lines:
1. Roots resolved (and the discrepancy note if the two spellings differ).
2. Clients scanned; how many logged; how many with no log.
3. Runs logged in total; new since last run if known.
4. Open findings by severity; anything newly escalated or recurring.
5. Gaps detected, most severe first.
6. Where the dashboard was written (Admin Caillin path or the `docs/` fallback).

## Hard limits

- Read-only over client folders. Writes only `docs/audit-state.json` and the one
  dashboard HTML.
- Never resolves, edits, or deletes a changelog entry. Only `changelog.py resolve`
  (run by the responsible skill/human) changes a flag's resolution.
- Never blocks a pipeline. The end-of-pipeline refresh is best-effort.
- Client names come only from folder names; flag text only from what a skill
  wrote. Nothing is invented. Because the dashboard identifies real clients by
  name, it lives only in the Admin folder — never publish or copy it elsewhere.
```
