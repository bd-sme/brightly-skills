# super-insurance-tracker

A Brightly / OpenClaw skill that compiles a **Super & Insurance Client Tracker**
across the Brightday "Current Clients" book. It reads each client's file
(Statement of Advice, KYC file note, Fact Find, OFA, application form, insurance
docs), extracts the super rollover, insurance, advice-fee and processing
details, and renders **one row per client** into:

- a styled **HTML** table that exports straight to Excel (Download buttons), and
- a real **`.xlsx`** workbook alongside it.

Scope a run to the **whole book**, a **named client**, an **adviser**, or a
**list**. Anything the file doesn't contain (new account/policy numbers,
application status, commencement dates, ATP / file-completed dates, fee consent)
is marked **`TBC`** — the skill never invents values.

Primary trigger: **"run book update"** (also "update the book", "run book update
for [client/adviser]", "build/update the super & insurance tracker",
"tracker for [adviser]'s clients").

Run behaviour: **incremental** (skips clients already run unless you say
"check"/"recheck"/"refresh"), **shows an approx time + $ estimate and waits for
confirmation** before extracting, can run in **batches of ≤30**, and writes the
HTML + Excel to **`Client Folders/Brightly/`**.

## Files

| Path | Purpose |
|---|---|
| `SKILL.md` | Workflow + trigger for the agent. |
| `references/columns.json` | The 37 columns, grouping, colours — single source of truth. |
| `references/field-guide.md` | Where each column comes from, how to normalise, TBC vs N/A. |
| `scripts/discover_clients.py` | Enumerate Current Clients and classify each client's docs. |
| `scripts/plan_run.py` | Pick clients to process (skip already-run), batch (≤30), estimate time/$. |
| `scripts/extract_client_docs.py` | Convert one client's docs → a labelled text bundle to read. |
| `scripts/build_tracker.py` | Render rows → HTML + xlsx, merge into the ledger (incremental). |
| `requirements.txt` | `python-docx`, `openpyxl`, `pdfplumber`. |

## Quick run (single client)

```bash
ROOT=".../Client Folders/Current Clients"
python3 scripts/discover_clients.py --root "$ROOT" --client "Client One" --out /tmp/m.json
python3 scripts/extract_client_docs.py --manifest /tmp/m.json --client "Client One" --out /tmp/c.txt
# read /tmp/c.txt against references/field-guide.md, write /tmp/rows.json
python3 scripts/build_tracker.py --rows /tmp/rows.json --outdir "./out" --scope "Client One"
```

## Install on Brightly

```bash
cp -r super-insurance-tracker ~/.openclaw/skills/
pip3 install -r ~/.openclaw/skills/super-insurance-tracker/requirements.txt
openclaw gateway restart
```

`.docx` / `.pdf` / `.xlsx` are read natively (no LibreOffice or pandoc needed).
Legacy `.doc` files use LibreOffice if present, else are skipped with a note.
