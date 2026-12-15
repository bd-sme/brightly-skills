# Field guide — Super & Insurance Client Tracker

One row per client. For each column: the **primary source** document, what to
capture, how to normalise it, and when to write **TBC**.

Golden rules:

- **Only record what the documents say.** Never infer or invent a value. If it
  isn't in the file, the cell is `TBC` (rendered amber for manual completion).
- **Source priority for recommendations:** the **Statement of Advice** is the
  source of truth for everything recommended (fund "to", investment option,
  insurance recommendations, advice fees). The **Fact Find / KYC** are the
  source for the *existing* position and client details.
- Keep values **short and cell-sized** (a figure, a fund name, a status), not
  prose. The one exception is *Reason for Retaining Balance* and *Notes*.
- Money as `$12,345` (no cents unless material). Percentages as `0.77%`.
  Dates as `DD/MM/YYYY`. Yes/No as `Yes` / `No`.
- A field that is genuinely **not applicable** (e.g. no insurance advice) →
  write `N/A`, not `TBC`. `N/A` = deliberately nothing; `TBC` = should exist,
  not found.

Doc read order per client (see `extract_client_docs.py`): KYC → Fact Find →
SOA → OFA → App form → Insurance → Consent.

---

## Client Details

| Column | Primary source | Capture / normalise |
|---|---|---|
| **Client Name** | Folder name / KYC / SOA cover | Full name as on the SOA. |
| **Age** | Fact Find (DOB) or KYC | Age in years. If only DOB, compute at report date. |
| **Adviser Name** | KYC file note header; SOA "Your adviser"; Fact Find | The financial adviser (not paraplanner). |
| **New or Existing Client** | KYC / file note context | `New` (first SOA) or `Existing` (review / subsequent advice). If unclear from the file, `TBC`. |
| **Advice Type (Full / Limited)** | SOA scope section; KYC agreed scope | `Full Advice` or `Limited Advice` (a.k.a. scoped). Match the SOA's own wording. |

## Superannuation Details

| Column | Primary source | Capture / normalise |
|---|---|---|
| **Existing Super Fund (From)** | Fact Find / SOA "current" column | Fund being rolled *from* (e.g. `AustralianSuper`, `BT Panorama`). |
| **Existing Super Balance** | Fact Find / SOA current | Balance of the existing fund, `$`. |
| **Recommended Super Fund (To)** | SOA recommendation | Fund rolled *to* (usually `DASH Super Simplifier` / `DASH Wealth Simplifier`). |
| **New Super Account Number** | Application form (Dash App Form); welcome/confirmation | Account/member number. Usually **not** in the SOA → often `TBC`. |
| **Rollover Amount** | SOA recommendation | Amount to roll over, `$`. |
| **Full or Partial Rollover** | SOA | `Full` or `Partial`. |
| **Balance Retained in Existing Fund** | SOA | Amount kept in the old fund, `$`. `$0` if full rollover. |
| **Reason for Retaining Balance** | SOA rationale | Short reason (e.g. "retain insurance in existing fund", "in-specie CGT"). Blank/`N/A` if full rollover. |
| **Investment Option / Fund Name** | SOA recommendation | Investment model (e.g. `Pearl Plus Growth`, `Pearl X Balanced`, `Pearl Lite`). |
| **Client Risk Profile** | SOA / KYC assessed profile | `Conservative` / `Moderate` / `Balanced` / `Growth` / `High Growth` (+ `High Conviction` if used). Record the **recommended** profile; note an adviser override in Notes. |
| **Pension or Accumulation Account** | SOA account type | `Accumulation`, `Account Based Pension`, or `TTR`. |

## Insurance Details

If the advice includes **no insurance**, set the insurance columns to `N/A`
(not `TBC`) and note "No insurance advice" in Notes.

| Column | Primary source | Capture / normalise |
|---|---|---|
| **Existing Insurer (From)** | Fact Find / SOA current cover | Current insurer, or `None`. |
| **Existing Insurance Cover** | Fact Find / SOA current | Existing cover, e.g. `Life $150k, TPD $150k`. |
| **New Insurer** | SOA recommendation / quote | Recommended insurer (e.g. `NEOS`, `AIA`, `TAL`, `Zurich`). |
| **New Insurance Policy Number** | Application confirmation / policy schedule | Policy number. Rarely in the SOA → usually `TBC`. |
| **New Insurance Cover** | SOA recommendation | Recommended cover, e.g. `Life $500k, TPD $500k, IP $6,250/mth`. |
| **Insurance Premium** | SOA / quote | Total annual premium, `$ p.a.` Use the *after-rebate* figure if both shown; note gross in Notes if relevant. |
| **Insurance Ownership (Super / Personal)** | SOA structure | `Super`, `Personal`, or a split (`Life/TPD Super; IP Personal`). |
| **Upfront Insurance Commission** | SOA fee disclosure / quote | Upfront commission `%` (or `$`). |
| **Ongoing Insurance Trail Commission** | SOA fee disclosure / quote | Ongoing/trail commission `%` (or `$`). |
| **Insurance Application Status** | App form / file note / workflow | e.g. `Applied`, `Underwriting`, `In force`, `Not proceeded`. Usually `TBC` at SOA stage. |
| **Insurance Policy Commencement Date** | Policy schedule / confirmation | `DD/MM/YYYY`. Usually `TBC` at SOA stage. |

## Advice Fees

| Column | Primary source | Capture / normalise |
|---|---|---|
| **Upfront Advice Fee Charged** | SOA fee section / OFA | One-off advice fee, `$` (incl. GST as stated). |
| **Upfront Fee Payment Method (Super / SMSF / Bank)** | SOA / consent | How the upfront fee is paid: `Super`, `SMSF`, or `Bank`. |
| **Ongoing Fee Arrangement Fee** | OFA document / SOA | Ongoing annual fee, `$ p.a.` (or `%` if stated that way). |
| **OFA Commencement Date** | OFA document | `DD/MM/YYYY`. |
| **OFA Renewal Date** | OFA document | `DD/MM/YYYY` (commencement + 12 months). |
| **Product Fee Consent Completed** | Product/platform fee consent form | `Yes` / `No` / `TBC`. (Consent to deduct the adviser fee from the product.) |
| **Licensee Fee Consent Completed** | Licensee fee consent form | `Yes` / `No` / `TBC`. |

## Processing & Completion

| Column | Primary source | Capture / normalise |
|---|---|---|
| **Authority to Proceed Date** | Signed ATP / signed SOA date | `DD/MM/YYYY`. `TBC` if not yet signed. |
| **File Completed Date** | File note / workflow | `DD/MM/YYYY` the file was completed. Usually `TBC` for in-progress files. |
| **Notes or Comments** | Anywhere | Anything material a reviewer should see: adviser overrides, split ownership, "insurance in underwriting", data conflicts between KYC and SOA, gross-vs-rebated premium, etc. Keep to one or two short sentences. |

---

### TBC vs N/A quick test

- The document *should* contain it but you couldn't find it, or it happens
  later in the process (account/policy numbers, application status,
  commencement dates, consent, completion dates) → **`TBC`**.
- The item genuinely does not apply to this client (no insurance advice, full
  rollover so nothing retained) → **`N/A`** (or `$0` where a figure is natural).

When KYC and SOA disagree on a value, record the **SOA** value and flag the
disagreement in **Notes** — do not silently pick one.
