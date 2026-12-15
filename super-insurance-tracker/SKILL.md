---
name: super-insurance-tracker
description: Compiles a book-wide Super & Insurance Client Tracker (one row per client) by reading each client's SOA, KYC note, Fact Find, OFA and insurance docs and writing a styled HTML table plus Excel workbook to the Brightly folder. Trigger phrase: "run book update".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
      pip: ["python-docx", "openpyxl", "pdfplumber"]
---

# Super & Insurance Client Tracker (Brightday)

Builds a book-wide (or scoped) tracker of each client's super rollover,
insurance, advice-fee and processing status by **reading the client files** and
compiling one row per client into an HTML table that exports to Excel.

## What this skill is and is not

- It **compiles what the documents say** into a tracker for a human to review
  and complete. It never invents a value; anything not found is `TBC`.
- It reads **only** each client's own file set. The Statement of Advice is the
  source of truth for recommendations; the Fact Find / KYC for the existing
  position and client details. See `references/field-guide.md`.
- It does not lodge, submit, or change anything. Output is a report.

## Inputs

Client folders live under the Brightday "Current Clients" library. On Brightly
(macOS / OneDrive sync) the root is:

```
/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Client Folders/Current Clients
```

(If that path differs on the host, find the "Current Clients" folder under the
synced "Brightday Australia - Documents" library.) Each client folder holds some
of: a Statement of Advice, a KYC File Note, a Fact Find `.xlsx`, an OFA, a Dash
application form, and insurance docs — often under subfolders (`SOA Draft/`,
`On Boarding/`, `Fact Find/`, `Paraplanning Research/`) or dumped in an
`... Archive/` folder. Structure is inconsistent, so discovery searches
recursively.

**Output location.** The tracker (HTML + Excel) and its canonical ledger are
written to the **"Brightly" folder under "Client Folders"**:

```
/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Client Folders/Brightly
```

Create it if it does not exist. The ledger `Super_Insurance_Tracker_rows.json`
lives there too and is what makes runs incremental — do not delete it.

## Workflow

### 0. Resolve scope

- **Whole book** (default) — "run book update".
- **A client** — "run book update for [name]".
- **A list** — comma-separated names.
- **An adviser** — scope to that adviser (filter by *Adviser Name*, read from
  the file, after extraction).

### 1. Discover client folders and their documents

```bash
ROOT="/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Client Folders/Current Clients"
OUT="/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Client Folders/Brightly"

python3 scripts/discover_clients.py --root "$ROOT" --out /tmp/manifest.json          # whole book
# or --client "Client One" / --list "Client One,Client Two" to narrow the manifest
```

The manifest classifies each client's best candidate per doc type (`soa_draft`,
`soa_signed`, `kyc`, `fact_find`, `ofa`, `app_form`, `insurance`, `consent`).

### 1.5. Plan the run — INCREMENTAL, and show the cost/time estimate FIRST

This step is mandatory. It decides which clients actually need doing (skipping
ones already run) and prints the estimate you MUST show the user before any
extraction.

```bash
python3 scripts/plan_run.py --manifest /tmp/manifest.json \
    --ledger "$OUT/Super_Insurance_Tracker_rows.json" \
    --batch-size 30 --workdir /tmp/tracker_run
# add --recheck to re-do clients already run; --client/--list to narrow scope
```

- **Incremental:** clients already in the ledger with a `_run_date` are skipped.
  A plain "run book update" therefore only processes new/never-run clients. Only
  when the user says "check"/"recheck"/"refresh" (a client or the whole book) do
  you pass `--recheck` (optionally scoped with `--client`/`--list`).
- **Cost/time flag:** `plan_run.py` prints "To process now: N", an approx **token
  count, $ cost and minutes**. **Show the user this estimate and get a yes before
  running.** Say plainly it is a rough estimate.
- **Batching (≤30):** offer to run in batches of at most 30 clients "to reduce
  cost and compute". If they accept (or for any large run), pass `--batch-size 30`
  — `plan_run.py` writes `batch_NN_clients.json` files and caps any larger value
  at 30. Run one wave of batches, build (step 3, which merges into the ledger),
  then continue with the next wave; each batch is safe to stop between.
- If "To process now" is 0, tell the user the book is already up to date and stop
  (no cost). Offer a recheck if they want to refresh anyway.

### 2. For each client to process, extract the documents and read them

Work through the current batch (`/tmp/tracker_run/batch_NN_clients.json`) or the
scoped list. For each client:

```bash
python3 scripts/extract_client_docs.py --manifest /tmp/manifest.json \
    --client "Client One" --out /tmp/client.txt --cap 120000
```

Use a LARGE `--cap` (~120000). The default is smaller and can truncate a long
SOA right at the insurance/fee section — bumping the cap ensures the recommended
cover, premium, commissions and advice-fee tables are captured.

This writes one labelled text bundle (KYC → Fact Find → SOA → OFA → App form →
Insurance → Consent). **Read the bundle with `references/field-guide.md` open**
and fill a row object keyed by the column keys in `references/columns.json`.

- Record recommendations from the SOA; existing position from Fact Find/KYC.
- Money `$12,345`, percentages `0.77%`, dates `DD/MM/YYYY`, Yes/No as `Yes`/`No`.
- Not found but should exist / happens later → `TBC`. Genuinely not applicable
  (e.g. no insurance advice) → `N/A`. Never guess.
- KYC and SOA disagree → record the SOA value, flag it in **Notes**.

Collect this batch's rows into one JSON file — either a bare list or
`{"meta": {...}, "rows": [ ... ]}`:

```json
{ "meta": {"scope": "Whole book", "date": "2026-07-30"},
  "rows": [ {"client_name": "Client One", "age": "41", "adviser_name": "...", "...": "..."} ] }
```

Write the rows file as you go so a failure mid-batch doesn't lose progress. A
client with no documents at all still gets a row (its fields all `TBC`) so it is
recorded as run and not re-attempted next time.

**Log genuine anomalies to that client's own changelog** (`[ClientFolder]/Brightly/changelog.json`
— the shared audit trail the SOA-generation skills and `soa-compliance-check` also
write to). This tool is read-only and never fixes anything, so every flag is
`resolution: "unresolved"`. Only log the two cases explicitly called out above — not
every ordinary `TBC` (most clients have some, and logging all of them would be noise,
not signal):
- **KYC/SOA disagreement** — `severity: "material"`, `field`: the disagreeing
  column, `issue`: what each source says.
- **No documents found at all for this client** — `severity: "minor"`, `field:
  "documents"`, `issue: "No SOA/KYC/Fact Find/OFA found in the client folder"`.

```bash
python3 scripts/changelog.py append \
  --client-folder "<that client's folder root>" \
  --entry "/tmp/tracker_run/[client]_changelog_entry.json"
```

with `{"skill": "super-insurance-tracker", "trigger": "run book update", "status": "completed", "flags": [...]}`.
Skip this entirely for a client with no anomaly — don't call it just to log an empty `flags: []`.

### 3. Build the tracker (merges into the ledger)

Build into the Brightly folder, **merging into the existing ledger** so this
run's rows are added to what's already there rather than overwriting the book:

```bash
python3 scripts/build_tracker.py --rows /tmp/rows.json \
    --outdir "$OUT" \
    --merge-into "$OUT/Super_Insurance_Tracker_rows.json" \
    --scope "Whole book" --date 2026-07-30
```

(On the very first run there is no ledger yet — omit `--merge-into`; it is
created.) Writes into `$OUT` = `.../Client Folders/Brightly/`:

- `Super_Insurance_Tracker_<date>.html` — styled, grouped-header table with a
  sticky client column, a filter box, TBC cells highlighted amber, and
  **Download Excel (.xls)** / **Download CSV** buttons.
- `Super_Insurance_Tracker_<date>.xlsx` — a real Excel workbook (merged group
  headers, frozen client column, auto-filter, TBC cells amber, "About" sheet).
- `Super_Insurance_Tracker_rows.json` — the canonical ledger (stamps each
  processed client with `_run_date`). This is what step 1.5 reads to skip
  already-run clients. Keep it.

Each processed client is stamped run; scaffold/placeholder-only rows are not, so
they stay on the to-do list. If running in batches/waves, run steps 2–3 per wave;
the ledger accumulates across waves.

### 4. Report back

Tell the user the scope, how many clients were processed this run (and how many
were skipped as already-run), where the files are (the Brightly folder), and a
short "needs attention" note: how many cells are `TBC` and which clients had no
SOA / no documents (those rows will be mostly TBC).

## Column schema

The 37 columns and their grouping (Client Details, Superannuation Details,
Insurance Details, Advice Fees, Processing & Completion) are defined once in
`references/columns.json` and drive both the HTML and the xlsx. To add/rename a
column, edit that file and document it in `references/field-guide.md`.

## Environment notes

Scripts need Python 3 with `python-docx`, `openpyxl`, and `pdfplumber`
(`pip3 install -r requirements.txt`). `.docx`/`.pdf`/`.xlsx` read natively with
no LibreOffice or pandoc dependency. Legacy `.doc` files (some older insurance
summaries) need LibreOffice/`soffice` on PATH; without it they're skipped with a
note and you read the `.pdf`/`.docx` equivalent instead. `pdftotext` and `pypdf`
are used as PDF fallbacks if `pdfplumber` is unavailable.
