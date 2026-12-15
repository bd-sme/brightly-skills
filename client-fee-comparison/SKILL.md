---
name: client-fee-comparison
description: Calculates and compares client fees across Australian super, pension, IDPS/wrap platforms and managed funds (like WealthSolver or ProductRex) and produces a Fee & Features comparison (current vs recommended) as Word + Excel in the client's Brightly folder. Trigger phrase: "run fee skill on [client]".
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
      pip: ["openpyxl", "python-docx"]
---

# Client Fee Comparison (Australian financial advice)

Turn a client scenario into a WealthSolver/ProductRex-style fee analysis: every fee the client pays on each product, in dollars and % p.a., with current vs proposed side by side, delivered as an Excel workbook with live formulas.

## Why care about precision

This output feeds Statements of Advice and product-replacement disclosure (s947D). A wrong tier calculation or a missed expense-recovery fee is a compliance problem, not a rounding error. Use the bundled scripts for all arithmetic — never compute tiered fees by hand — and always disclose data currency.

## Data source of truth

All fee reference data lives in this skill's `data/` directory in the GitHub repo — it is the single source of truth. **Do not read fee schedules from local spreadsheets on the device** (e.g. the Super Simplifier / Wealth Simplifier calculators in OneDrive). When a fee schedule changes, update the JSON in `data/`, commit it to GitHub, and redeploy the skill to Brightly. The bundled DASH Super Simplifier and Wealth Simplifier schedules already encode the Brightday-negotiated fee structure.

**DASH Pearl portfolios (MDA cost + assets).** The recommended-side managed-account cost and underlying investment cost for each Pearl model portfolio come from the **Pearl Fact Sheets**:

> SharePoint → *Brightday Australia* → `Shared Documents/Admin ( Do Not Touch )/Templates/Pearl Factsheets`

These are captured into `data/dash_pearl_portfolios.json` (per portfolio: `mda_management_pct` = the factsheet "Mgt Fee", `icr_pct` = the factsheet "ICR", plus the asset allocation), with the constant DASH Investment Services MDA operator fees (admin $120 p.a. + provider 0.03%) in `mda_operator`. When new factsheets are published, refresh the JSON and redeploy:

```bash
python3 scripts/build_pearl_data.py "<path to the Pearl Factsheets folder>"
```

Full security-level holdings for a portfolio (if needed) are in the DASH *MDA Schedule 2* PDFs alongside the factsheets.

**Client-facing name ↔ factsheet family:** *Pearl Lite* = **Pearl X (SAA)** (Mgt Fee 0.30%); *Pearl X* = **Pearl X (DAA)** (Mgt Fee 0.55%); *Pearl Plus* = **Pearl Plus** (Mgt Fee 0.77%). Each portfolio entry carries both names in `aliases`, so a scenario can use either — but output and client documents use only the client-facing name (Pearl Lite / Pearl X / Pearl Plus), never SAA/DAA. (Note: a few older SOAs bundle the MDA management fee into a single "investment fee" line and omit the MDA breakdown — the skill itemises it per the factsheets.)

## Output format

The comparison is presented in the **Brightday SOA fee-table layout** — the Current vs Recommended table that appears in a Statement of Advice:

```
Status                    Current              Recommended
Product                   <current product>   <recommended product>
Balance                   $X                   $X
Transaction Fees
  Brokerage / Switch / Buy-Sell / Subtotal    (contingent — excluded from Total)
Ongoing Fees
  Investment Fee / Sliding Admin Fee / Admin Fee (Flat) / Expense Recovery Fee / Sub-Total
Managed Account (MDA)     Service Not Provided / MDA Admin, Provider, Management   (only if used)
Total (ongoing product cost)
Ongoing Adviser Service Fee                    (shown separately)
```

Each cell shows `$ amount (% p.a.)`. The **Total** is the ongoing product cost (platform administration + investment + managed account); transaction fees are contingent and excluded; adviser service fees are shown separately below the Total.

## Workflow

### Step 0 — File discovery (client mode)

**When called automatically from soatool**, the client name, Fact Finder path, output `Brightly\` folder, recommended product/Pearl portfolio and adviser-fee arrangement are passed in directly — skip this step and go to Step 1.

**When triggered manually** with a client name ("run fee skill on [client]"), find everything first:

- **Client folder** — search under `Current Clients\` or `New Business Clients\` in the SharePoint Client Folders root (case-insensitive partial match on surname/first name). If none match, ask; if several, list and ask which.
- **Current products & investments** — read from the client's Fact Finder (`Fact Finder\*.xlsx`, Fact Finder tab / Multiple Investments tab): current product(s), balance(s) and investment options. Resolve ICRs by ticker/APIR from the bundled data, else take the PDS figure. **Only include a fund if its Fact Finder "Fund Type (Accumulation/Defined Benefit)" cell reads Accumulation or is blank** (blank defaults to Accumulation, matching soatool/kycnote convention) — see *Fund Type filter* under Step 1.
- **Recommended product** — the DASH recommendation for this client. If a finalised SOA is in the client folder, read the recommended product and Pearl portfolio from it; otherwise ask the adviser which Pearl portfolio (e.g. "Pearl X High Growth") and confirm the DASH product.
- **Adviser fee** — from the client's OFA / SOA if present, else ask (default nil on the current side, the agreed ongoing % on the recommended side).
- **Output** — save both deliverables to `[ClientFolder]\Brightly\` (create it if missing):
  ```
  [ClientFolder]\Brightly\Fee Comparison - [Client Full Name].docx
  [ClientFolder]\Brightly\Fee Comparison - [Client Full Name].xlsx
  ```

Then build the scenario JSON (Step 1) from what you found and proceed. Only ask the adviser when something material is genuinely missing.

### Step 1 — Gather the scenario

Collect for each account (current AND proposed):

- Owner and product (platform + menu, e.g. "HUB24 Super, Choice menu") and whether super, pension, or IDPS
- Balance
- Investment options with weights.
  - **Current side — read from the client's Fact Finder.** The current investment options are recorded in the Fact Finder spreadsheet, on the **Fact Finder tab** or the **Multiple Investments tab** (as used by the `kycnote`/`soatool`/`inscalc` skills). Take the current holdings and balances from there. For common ETFs and managed funds, give the ticker/APIR code — `data/investment_fees.json` has indicative ICRs for ~30 mainstream holdings; ~6,100 more resolve from `data/morningstar_fees.json` by ticker/APIR. Super/pension investment options with no APIR code (most industry and public-sector funds, e.g. AustralianSuper Balanced) resolve from the Morningstar **Super Screener** export by exact option name: run `python scripts/super_screener.py search "<fund> <option>"`, then give the holding as `{"super_option": "<exact name>", "weight": …}`, choosing the Sup / Pen / TTR variant that matches the account. For anything else, supply the ICR and transaction costs % from the PDS/fact sheet. User/PDS figures always override the bundled tables.

    **Fund Type filter (Accumulation only).** Each fund column on the Fact Finder's Fact Finder tab has a **"Fund Type (Accumulation/Defined Benefit)"** cell (row 91). Set the account's `account_type` from that cell verbatim. Any fund that is **not Accumulation** — Defined Benefit, Insurance Only, Pension, or anything else — has no comparable ongoing product fee and **must be excluded from the fee comparison entirely**: don't add it to the scenario's `accounts` list at all if you're pre-filtering, or set `account_type` on it and let the calculator exclude it and report it (see `account_type` below) — either way, its balance is never counted and no fee line is generated for it. A blank Fund Type cell defaults to Accumulation (same convention soatool uses). Tell the adviser in chat which funds were excluded and why, and check the Word/Excel output's caveats — an excluded-account line lists them automatically.
    **Match the current fund to its `product` key.** Before writing `custom_fees`, check whether the current fund is already in `data/platform_fees.json` — most industry funds and platforms are (Rest, AustralianSuper, Aware, Cbus, HESTA, HUB24, Netwealth, and more), just not always under the exact wording a Fact Finder cell uses. Use the fund's name as the `product` key or in `custom_fees.name`; an unrecognised or misspelled key raises an error naming the closest real matches — that's almost always the fund you meant, so use it rather than falling back to a hand-built `custom_fees` block. **Never write a `custom_fees` block that omits `admin_tiers`** — even setting `fixed_fee_pa: 0` doesn't excuse it; the calculator refuses a `custom_fees` block without an explicit `admin_tiers` (this is exactly how a fund's admin/sliding-admin fee has gone silently missing from a live SOA before — see `find_product_key`/`resolve_current_product` below for the fix that resolves a known fund automatically instead).
  - **Recommended side (DASH Pearl) — name the Pearl portfolio.** For a DASH recommendation, set `pearl_portfolio` on the account (e.g. `"Pearl Plus High Growth"`, `"Pearl X High Growth"`, `"Pearl Lite High Conviction"`). The calculator fills the underlying investment ICR **and** the managed-account (MDA) fees from `data/dash_pearl_portfolios.json`, which is built from the **Pearl Fact Sheets** (see *Data source of truth*). No need to look up the MDA cost by hand. **Client-facing names map to factsheet families:** *Pearl Lite* = Pearl X (SAA), Mgt Fee 0.30%; *Pearl X* = Pearl X (DAA), Mgt Fee 0.55%; *Pearl Plus* = Pearl Plus, Mgt Fee 0.77%. *Pearl X* and *Pearl Plus* also carry the DASH MDA operator fees (admin $120 + provider 0.03%); *Pearl Lite* has the management fee only. Use the client-facing name from the SOA/adviser.
- Cash allocation % (platforms require a minimum cash holding)
- Adviser fees: initial $ and ongoing ($ p.a. and/or % p.a.)
- Any linked family/spouse accounts (some platforms aggregate balances for fee tiers)
- **Partial rollover? (retaining the current fund for insurance).** If the recommendation keeps the client's current fund open with a residual balance to preserve existing insurance cover (a *partial* rollover — typical whenever the current fund carries insurance being retained), add `"partial_rollover": {"retention_floor": 10000}` to the scenario (top level), and give the **recommended DASH account the full pre-rollover balance** (same as the current fund). The engine retains `max($10,000, balance left behind)` in the current fund, moves the rest to DASH, and folds the retained fund's ongoing fees into the recommended column so the comparison reflects what the client actually keeps paying (see `references/scenario-schema.md`). If the adviser is leaving a specific larger amount behind, set `"balance_left_behind"`. For a **full** rollover (no insurance retained), omit `partial_rollover` entirely.
  - **Adviser fee on a partial rollover = the full balance** (owner decision 2026-11-02): the ongoing adviser service fee % applies to the full pre-rollover balance, including the amount kept in the old fund, matching the fee agreement and the SOA's service-fee table (e.g. 1.1% × $233,866.10 = $2,572.53, shown as 1.10% in both fee tables). The engine does this automatically — **never add an `ongoing_fixed` top-up** to make the figures agree (an old workaround; it now double-counts and prints a warning).

If the user gives a loose scenario ("client has $400k in ART, considering DASH Pearl Plus High Growth"), fill sensible defaults from `data/platform_fees.json` and `data/dash_pearl_portfolios.json`, state the assumptions you made, and proceed. Ask only when a missing input materially changes the answer (e.g. adviser fee arrangement).

### Step 2 — Verify fee data currency

Bundled fee data lives in `data/platform_fees.json`. Every product entry has `as_at`, `source` and `verified` fields. The bundled figures are **indicative** — platform fees change often.

**Superfund PDS folder — the fee-card intake source.** Brightday keeps current PDS / fee-card PDFs for super & pension products in SharePoint at `Admin ( Do Not Touch )/Superfund PDS` (`<Industry|Retail> Funds/<Fund>/<product>.pdf`). Rather than scanning that folder each run, resolve a fund's fee card through the committed index **`data/superfund_pds_index.json`** (fund → PDF path + the matching `product_key`). To add or verify a fund's fees:

**Always use the LATEST PDS (Brightday, 2026-11-09).** Superseded PDSs should be moved into an `Archive/` subfolder, but don't rely on it: before reading fees, **list the fund's folder and pick the most recent version first**. Brightday names PDS files with the issue date first (`20261001-Super Simplifier Product Disclosure Statement (PDS).pdf`), so the highest date prefix wins; ignore `Archive/` (`Old/`, `Superseded/`). If files aren't date-prefixed, open each one and compare the issue date on its cover / fees page. The index records `latest_pds` + `latest_pds_date` per fund (and `undated_pds: true` when dates must be checked inside the PDFs); `calc_fees.py` prints a ⚑ warning when a product's `as_at` is older than the latest PDS — relay it and re-verify before the figures reach an SOA.

1. Look the fund up in the index and list its folder; open the **latest** PDF (see above) from the Superfund PDS folder (synced under OneDrive on Brightly).
2. Read the **"Fees and costs"** section and take the administration fee (tiers/%, fixed $, caps, expense recovery), the flagship option ICR/transaction cost, and any nuances.
3. Update the `data/platform_fees.json` entry: set the figures, `source` to the PDS filename, `as_at` to the PDS date, and `verified` to today. Commit the refreshed data (the repo copy is what Brightly runs, so this keeps it fast — no PDF parsing at run time once cached).

Refresh the index with `python3 scripts/build_pds_index.py` whenever the folder changes (a new PDS added, an old one archived). As of 9 Nov 2026 it indexes 52 funds; only DASH's PDS is date-prefixed so far — the rest are flagged `undated_pds`.

- If you cannot verify, proceed but say clearly in the output and in chat: "Fee figures as at {as_at}, not verified against the current PDS — confirm before relying on this in an SoA."
- If a product isn't in `platform_fees.json`, add it from its PDS (via the index above, or the user's fee schedule) following the in-file schema — the calculator picks it up automatically. Custom one-off fees can be passed inline via `custom_fees` in the scenario JSON.

### Step 2.5 — Join the shared run queue

Before writing the deliverables below (Step 4 writes into the OneDrive-synced
client folder), join the cross-skill queue so this run doesn't collide with a
concurrent kycnote/inscalc/newsoatool/soatool run on the same machine:

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --begin client-fee-comparison
```

This blocks until it's this run's turn, printing an immediate "Brightly is
starting on this now" or a queue position + rough ETA — relay that line to the
user as-is. Keep the printed `TOKEN: ...` value — Step 5.5 needs it. (This
skill doesn't auto-trigger another queued skill the way kycnote/inscalc do, so
there's no ordering hazard here — just release it at Step 5.5 as normal.)

### Step 3 — Build the scenario JSON and calculate

Write a scenario file following `references/scenario-schema.md`, then run:

```bash
python3 scripts/calc_fees.py scenario.json
```

This prints a full breakdown per column (per account, per fee category, totals in $ and % p.a., and the delta between the first column and each other column). Sanity-check the output: does the effective admin % fall as balance rises (tiering working)? Do caps bind where expected?

### Step 4 — Produce the deliverables (Word + Excel)

Produce **both** documents — a Word comparison document (the SOA-format table) and an Excel workbook (the editable/auditable version):

```bash
python3 scripts/build_comparison_doc.py scenario.json "Fee Comparison - <Client Name>.docx"
python3 scripts/build_workbook.py       scenario.json "Fee Comparison - <Client Name>.xlsx"
```

- **Word (`.docx`)** — the Current vs Recommended fee table in the exact SOA layout (see *Output format* above), styled to match the SOA (navy header, shaded section rows, bold subtotals/Total), with the data-currency caveats beneath. This is the client-facing/SOA-ready deliverable.
- **Excel (`.xlsx`)** — the same table on a **Fee Comparison** sheet with $ and % columns; line-item dollar cells are editable (yellow) and the subtotals, Total and every % are live formulas, so the adviser can change a balance or fee and the sheet recalculates. A second **Assumptions & Data** sheet lists each product's as-at/source/verified status, the admin rates used, and the caveats.

**Save both to the client's Brightly folder**, following the same convention as the other skills:

```
[ClientFolder]/Brightly/Fee Comparison - <Client Full Name>.docx
[ClientFolder]/Brightly/Fee Comparison - <Client Full Name>.xlsx
```

On Brightly the client folder is under `/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/<Current Clients|New Business Clients>/<ClientName>/`. Create the `Brightly/` subfolder if it does not exist.

⚠️ **OneDrive deadlock on the file you just wrote:** a copy or read-back of the
`.docx`/`.xlsx` immediately after saving it here (e.g. for a Teams attachment or
review pass) can hit `OSError: [Errno 11] Resource deadlock avoided` — the
OneDrive File Provider hasn't finished settling from the write yet. This is the
same deadlock documented in kycnote/SKILL.md, just triggered by a write instead
of a read. **Do not treat it as a real failure on the first attempt.** Retry with
the same nudge: `open "<the file's containing folder>"`, wait ~5 seconds, then
retry the copy/read — a few attempts, since a fresh write can take longer than
one 5-second wait to settle.

### Step 4b — Features & Benefits comparison (s947D)

Cost is only one factor. For a product replacement, also compile a **features & benefits** comparison so the deliverable covers benefits, features and consequences of switching. It renders as a "Features & Benefits" section in the Word document and a sheet in the Excel workbook, on the **ProductRex Platform Features** taxonomy (Basic Features, Client Management, Adviser Tools, Cashflow Management, Investments) — see `references/features-taxonomy.md`.

**Rely on the features bank first.** Feature sets live in `data/platform_features.json`, keyed by the same product keys as `platform_fees.json`. If both the current and recommended products are in the bank, the comparison **populates automatically** — nothing to fetch. The DASH recommended set is always banked.

**When the current platform is NOT in the bank (a new platform), add it:**
1. **Best — a ProductRex output** (SharePoint → `Admin ( Do Not Touch )/Templates/ProductRex Output`). If one has the platform rated, import its column straight into the bank — this fills the deep Client Management / Adviser Tools / Investments rows that a PDS does not contain:
   ```bash
   python3 scripts/manage_features_bank.py import-productrex "<ProductRex.docx>" <product_key> --column current --name "<Platform>"
   ```
   Otherwise, web-search the fund + "PDS" / "fees and costs" / "product guide" and fetch the current document for the Basic Features.
2. Fill the taxonomy rows from that document. **Only record what the document states — never infer a feature from general knowledge.** Keep values short and comparable (Yes / No / short list), matching the bank's phrasing. Note the document date.
3. Write it back to the bank so it's there next time:
   ```bash
   python3 scripts/manage_features_bank.py set-platform <product_key> new_platform.json
   ```
   (`new_platform.json` = `{"name","type","as_at","source","verified":false,"last_checked","features":{...}}`.) Commit the updated bank to the repo.

Anything still missing renders as "Not stated — confirm against PDS". A scenario `features` block can also supply/override values inline for a one-off (see `references/scenario-schema.md`). If you cannot obtain a new platform's documents, say so and produce the fee comparison alone rather than guessing.

**There is no safe shortcut here — do the fetch, or leave the row blank.** Every override value **must** carry its own `source` (see `references/scenario-schema.md`). If you supply a value without a real source — because it's convenient, or "most funds do this" — it does **not** pass silently: the document renders it with an explicit **"⚠ supplied inline — not independently verified"** citation instead of a real PDS reference, visible to the adviser and the client. This is not a formatting detail to work around; it means the value was not actually checked. Either fetch the real document and cite it, write "Not stated — confirm against PDS" (by omitting the feature), or tell the paraplanner you couldn't verify it — never invent a plausible-sounding value to fill the cell.

### Step 4c — Monthly currency check (first skill run of each month)

On the **first use of the skill in a calendar month**, check the bank is still current before relying on it:

```bash
python3 scripts/manage_features_bank.py check --stamp
```

This flags any platform whose `last_checked` is older than the staleness threshold (6 months), and at the **1 July financial-year rollover** flags everything to re-verify against new PDSs. Re-verify the flagged platforms (fetch the current PDS, update via `set-platform`), commit the refreshed bank, then continue. The `--stamp` records that this month's review is done so it won't repeat until next month. The same discipline applies to `platform_fees.json` and `dash_pearl_portfolios.json` — treat 1 July as a full refresh.

### Step 5 — Present and caveat

Summarise the headline in chat: total cost p.a. for each scenario in $ and %, and the saving/cost of switching. Then attach the workbook. Always include these caveats (they are pre-written on the Notes sheet):

- Estimates based on fee schedules as at the dates shown; confirm against the current PDS before use in advice documents.
- One-year snapshot at the stated balance; fees change as balances change.
- Buy/sell spreads, brokerage and activity fees are one-off/contingent and shown as notes, not in the p.a. total.
- Cost is one factor — a s947D replacement analysis also requires benefits, features and consequences of switching.
- Insurance premiums are out of scope unless the user supplies them.

**If the Features & Benefits comparison flagged the current fund as unbanked** (the workbook's
Features & Benefits sheet / the Word doc's Features & Benefits section carries the
"⚠ ... is not yet in the features bank" note), **say so explicitly in chat too** — don't
let it sit only in the document where it can go unnoticed. Name the fund and point at the
fix, e.g.: *"Note: [Fund] isn't yet in the features bank, so its Features & Benefits row
are all 'Not stated' — flagged in the doc. Fetch its PDS/ProductRex and run
`manage_features_bank.py set-platform` to add it (see Step 4b) so future comparisons for
this fund populate automatically."* This is a real gap for the team to close, not
something to leave for them to discover on their own by opening the file.

### Step 5.5 — Log the run

Append one entry to the client's shared changelog (`[ClientFolder]\Brightly\changelog.json`
— read by `soa-compliance-check` and shared with every skill in the pipeline). Write a
JSON file and append it:

```bash
python3 ~/.openclaw/workspace/skills/client-fee-comparison/scripts/changelog.py append \
  --client-folder "<resolved client folder root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

Pass the **resolved** client folder path to `--client-folder` — never the literal
`[ClientFolder]` placeholder, or the entry logs against a folder that does not
exist. **Log the run even if the comparison failed:** on failure append a
`status: "failed"` entry with the reason in `notes`. Include a flag when the
current fund was unbanked (from Step 4b) — `severity:
"material"`, `field: "features_bank"`, `issue`: the same fund-name text as the
document's flag, `resolution: "unresolved"`. If the current fund WAS banked (no flag
in the document), `flags` is `[]`. This runs silently unless it errors — a changelog
write failure should never block the comparison being reported as done.

**Release the run-queue slot from Step 2.5 now.** Always release it here —
success or failure, same "runs no matter what" rule as the changelog write
above — an un-released slot wedges the queue for every other skill on the
machine.

```bash
python3 ~/.openclaw/workspace/shared/skill_queue.py --end "<token from Step 2.5>"
```

## Fee taxonomy (RG 97 aligned)

Categorise every fee under one of these headings so the output matches PDS disclosure language. Read `references/fee-methodology.md` before your first calculation for the details of each category, tier/cap mechanics, family grouping, and cash-account treatment.

1. **Administration fees and costs** — platform tiered % fees, fixed $ account fees, expense recovery, trustee/ORFR levies
2. **Investment fees and costs** — ICRs weighted by allocation, including performance fees
3. **Transaction costs** — disclosed transaction costs % (not buy/sell spreads)
4. **Adviser service fees** — initial and ongoing, deducted from the product
5. **Member activity fees** — switching, brokerage etc.; footnote only

## Bundled resources

- `data/platform_fees.json` — fee schedules for the DASH products plus common super/pension funds. Verified against PDS: Aware, Cbus, HESTA, UniSuper, CareSuper, QSuper, Media Super, MLC, Vanguard Super, AMP MyNorth, HUB24, Netwealth Super Accelerator (Plus & Core), CFS FirstChoice Wholesale, BT Panorama, Rest (and the DASH products; ART/Hostplus reconciled via `pds_example`). Indicative / to-verify: CFS Edge (not in the folder — the folder's "CFS" PDF is FirstChoice; keep confirming Edge separately) and Macquarie (not in the folder). Each entry carries `as_at`, `source`, `verified`. Single source of truth — update it here, not on the device.
- `data/investment_fees.json` — small curated table of ICRs/transaction costs for common holdings, keyed by ticker/APIR. Entries you verify against a PDS (set `verified`) take priority over everything except explicit user figures.
- `data/morningstar_fees.json` — bulk fee data for ~6,100 Australian ETFs and managed funds from a Morningstar export (TCR where available, else management fee — the entry's `fee_basis` says which). Beats unverified curated entries. Note: management-fee-basis entries may understate full RG 97 investment costs, and transaction costs are not included — add `txn_pct` from the PDS where material. Refresh by re-exporting from Morningstar and rebuilding this file.
  **Where it lives:** the file is built from Brightday's licensed Morningstar exports, so the public copy of this repo does not include it. A copy is kept in the SharePoint **Superfund PDS** folder (`Admin ( Do Not Touch )/Superfund PDS/morningstar_fees_<as-at date>.json`), next to the PDSs and the raw Morningstar exports. `scripts/mstar_location.py` finds it in this order: the `BRIGHTLY_MSTAR_FEES` environment variable (file or folder), this skill's `data/` folder, then the newest `morningstar_fees*.json` in the synced Superfund PDS folder (override the folder with `BRIGHTLY_SUPERFUND_PDS`). When rebuilding it, save the new dated copy there too. Never commit it to a public repo. If none is found, ask for the ICR from the PDS for any holding not in `data/investment_fees.json`.
- `Morningstar_Super_Screener_<YYYY-MM-DD>.xlsx` (SharePoint Superfund PDS folder, not in the repo) — Morningstar's super/pension/TTR option screener (~3,500 options): prospective TCR, else management fee. `scripts/super_screener.py` reads the newest export directly (override with `BRIGHTLY_SUPER_SCREENER`), keyed by APIR code and by exact option name (`super_option`). A fallback after `morningstar_fees.json`; the calculator's source note names the export and its date. Refresh by saving a newer dated export in the same folder. Licensed data: never commit the export or anything built from it.
- `Morningstar <YYYY-MM-DD>.xlsx` (SharePoint Superfund PDS folder, not in the repo) — Morningstar's ETF / LIC / MIS export (~590 listed holdings). `scripts/listed_export.py` reads the newest one directly (override with `BRIGHTLY_LISTED_EXPORT`), keyed by ticker: ETFs on management fee, LICs/LITs on ongoing charge where available. A 0% figure is treated as missing (the export shows blanks as 0 for some ETFs). A fallback after `morningstar_fees.json`; `python scripts/listed_export.py show <codes>` shows what it says. Licensed data: never commit the export or anything built from it.
- `data/dash_pearl_portfolios.json` — DASH Pearl model portfolios (21) from the Pearl Fact Sheets: per portfolio the MDA management fee, underlying ICR and asset allocation, plus the constant MDA operator fees. Name a portfolio via `pearl_portfolio` in the scenario and the calculator fills the recommended side.
- `scripts/build_pearl_data.py` — regenerates `data/dash_pearl_portfolios.json` from the Pearl Fact Sheets folder (requires `pdftotext`).
- `data/superfund_pds_index.json` — index of the **Superfund PDS** fee-card folder (`Admin ( Do Not Touch )/Superfund PDS`): each fund → its PDS PDF(s) + the matching `product_key`. The fee-card intake source for super/pension funds; lets Brightly find a fund's PDS without scanning SharePoint. Refresh with `build_pds_index.py`.
- `scripts/build_pds_index.py` — rebuilds `data/superfund_pds_index.json` from the Superfund PDS folder.
- `scripts/calc_fees.py` — deterministic fee engine (tiering, caps, grouping, transaction activity, MDA, Pearl-portfolio resolution). Use for every calculation.
- `data/platform_features.json` — the **features bank**: the ProductRex taxonomy + a `platforms` map (keyed like `platform_fees.json`) of banked feature sets (DASH, HUB24, …), plus the `_currency_review` marker. Both sides of the features comparison are read from here; new platforms are added with `manage_features_bank.py`.
- `scripts/manage_features_bank.py` — maintains the bank: `check` (monthly currency review + `--stamp`), `list`, `import-dash <ProductRex.docx>` (rebuild the DASH set + taxonomy), `import-productrex <docx> <key> [--column current|recommended]` (bank any platform's full feature column, incl. the deep rows), `set-platform <key> <json>` (bank a newly-fetched platform from JSON). Pre-seeded with 29 platforms — DASH; wraps (HUB24, Netwealth, BT Panorama, CFS Edge, Macquarie, Praemium, Expand Essential, AMP MyNorth); industry/other funds (AustralianSuper, Hostplus, Rest, Cbus, ART, Aware, UniSuper, HESTA, CareSuper, QSuper, Media Super, MLC, Vanguard Super, Acclaim, Team Super, BUSSQ, Auxilium, Mercer Super Trust, GuildSuper, CFS FirstChoice). Basic Features come from each platform's PDS or from the ProductRex table embedded in finalised Brightday SOAs (`Client Folders/Current Clients`); the recommended DASH column is fully rated. Deeper rows for a current platform fill only when a ProductRex output rates it — import with `import-productrex`.
- `scripts/soa_layout.py` — shared row model that maps the calc output into the SOA comparison layout; used by both builders so Word and Excel stay identical.
- `scripts/features_layout.py` — shared model that reads the current + recommended feature sets from the bank (scenario `features` block overrides) for the comparison.
- `references/features-taxonomy.md` — the feature categories/rows and the sourcing rules (bank first; new platforms from the PDS, cited; monthly currency check).
- `scripts/build_comparison_doc.py` — generates the Word deliverable in SOA table layout (requires `python-docx`).
- `scripts/build_workbook.py` — generates the Excel deliverable with live formulas (requires `openpyxl`).
- `scripts/build_web.py` — regenerates the single-file browser calculator from the bundled data.
- `references/scenario-schema.md` — the scenario JSON format (including `activity_fees` and `mda`) with a worked example.
- `references/fee-methodology.md` — how each fee category is calculated and presented; read when handling an unfamiliar fee structure.
