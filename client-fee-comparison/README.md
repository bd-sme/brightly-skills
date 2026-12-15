# client-fee-comparison — Client Fee Comparison

Turns a client scenario into a WealthSolver/ProductRex-style fee analysis: every fee a client pays on each product (super, pension, IDPS/wrap platforms and managed funds), in dollars and % p.a., with **current vs proposed** side by side. Output is an Excel workbook with live tier formulas, mirroring the standard SoA fee-disclosure table (RG 97 categories).

Built for product-replacement analysis and s947D fee disclosure. All arithmetic is done by the bundled deterministic engine — tiered fees are never computed by hand.

## How it runs

- **As part of `soatool`** — a "run soatool" run automatically triggers this skill after the SOA is generated, producing the Fee & Features comparison into the client's `Brightly\` folder (see soatool SKILL.md Step 5.5).
- **Standalone / re-run** — "**run fee skill on [client]**" (or "fee comparison for [client]"). It locates the client folder, reads current products from the Fact Finder and the recommended DASH/Pearl portfolio, and regenerates the comparison. Use this to re-run after a change without regenerating the whole SOA.

---

## Inputs

The skill works from a **scenario JSON** (see `references/scenario-schema.md`) describing each account, current and proposed:

| Field | Notes |
|---|---|
| Owner + product | e.g. "HUB24 Super, Choice menu"; super / pension / IDPS |
| Balance | Account balance in $ |
| Investment options + weights | Ticker/APIR resolves ICRs from the bundled data; user figures always override |
| Cash allocation % | Platforms require a minimum cash holding |
| Adviser fees | Initial $ and ongoing ($ p.a. and/or % p.a.) |
| Linked family/spouse accounts | Some platforms aggregate balances for fee tiers |

A loose brief ("client has $400k in ART, considering HUB24") is enough — the skill fills sensible defaults from the bundled data, states its assumptions, and proceeds.

**Scope — Accumulation accounts only.** A fund is only included if its Fact Finder "Fund Type" is Accumulation or blank. Defined Benefit, Insurance Only, Pension and any other non-Accumulation fund are excluded automatically — no balance counted, no fee line generated — and listed in a caveat on both deliverables so the adviser can see what was left out and why. See `account_type` in `references/scenario-schema.md`.

---

## Outputs

Both are produced and saved to the client's Brightly folder (`[ClientFolder]/Brightly/Fee Comparison - <Client>.docx` / `.xlsx`):

| File | Contents |
|---|---|
| Word comparison document (`.docx`) | The Current vs Recommended fee table in the **Brightday SOA layout** (Status / Product / Balance, then Transaction Fees, Ongoing Fees, an optional Managed Account (MDA) section, a Total, and the ongoing adviser service fee shown separately), each cell `$ amount (% p.a.)`, styled to match the SOA, with data-currency caveats. Optionally followed by a **Features & Benefits** comparison (s947D). Client-facing / SOA-ready. |
| Fee-comparison workbook (`.xlsx`) | Same table on a **Fee Comparison** sheet with editable $ line-item cells and live-formula subtotals/Total/percentages, an **Assumptions & Data** sheet, and (when supplied) a **Features & Benefits** sheet. |

The **Features & Benefits** comparison (optional) uses the ProductRex taxonomy and a **features bank** (`data/platform_features.json`) keyed like `platform_fees.json`: when both products are banked it populates automatically. New platforms are added from their PDS/ProductRex output and reused; a monthly currency check (`manage_features_bank.py check`) flags stale entries. See `references/features-taxonomy.md`.

The **Total** is the ongoing product cost (platform administration + investment + managed account). Transaction fees are contingent one-offs shown for transparency but excluded from the Total; adviser service fees are shown separately.

---

## Scripts

| Script | Purpose |
|---|---|
| `scripts/calc_fees.py` | Deterministic fee engine (tiering, caps, family grouping, transaction activity, MDA, Pearl-portfolio resolution). Prints a full per-column breakdown. Use for every calculation. |
| `scripts/build_pearl_data.py` | Regenerates `data/dash_pearl_portfolios.json` from the Pearl Fact Sheets folder. Requires `pdftotext`. |
| `scripts/soa_layout.py` | Shared row model mapping the calc output into the SOA comparison layout; keeps Word and Excel identical. |
| `scripts/build_comparison_doc.py` | Generates the Word deliverable in SOA table layout. Requires `python-docx`. |
| `scripts/build_workbook.py` | Generates the Excel deliverable with live formulas. Requires `openpyxl`. |
| `scripts/build_web.py` | Regenerates the single-file browser calculator from the bundled data + `web_template.html`. |

```bash
python3 scripts/calc_fees.py scenario.json
python3 scripts/build_comparison_doc.py scenario.json "Fee Comparison - Client.docx"
python3 scripts/build_workbook.py       scenario.json "Fee Comparison - Client.xlsx"
```

---

## Data

| File | Contents |
|---|---|
| `data/platform_fees.json` | Fee schedules for common platforms/funds (DASH Super Simplifier, DASH Wealth Simplifier (Brightday), HUB24, Netwealth, CFS Edge & FirstChoice, BT Panorama, Macquarie Wrap, AustralianSuper, ART, Hostplus) plus indicative current industry funds (Aware, Rest, Cbus). Each entry has `as_at`, `source`, `verified`. **This repo file is the single source of truth — update it here and redeploy, never read fee schedules from local device spreadsheets.** |
| `data/investment_fees.json` | Curated ICRs/transaction costs for ~30 mainstream holdings, keyed by ticker/APIR. Verified entries take priority over everything except explicit user figures. |
| `data/morningstar_fees.json` | Bulk fee data for ~6,100 Australian ETFs and managed funds from a Morningstar export (TCR where available, else management fee — see `fee_basis`). |
| `data/dash_pearl_portfolios.json` | DASH Pearl model portfolios (21) from the **Pearl Fact Sheets** (SharePoint: `Admin ( Do Not Touch )/Templates/Pearl Factsheets`): per portfolio the MDA management fee, underlying ICR and asset allocation, plus the constant MDA operator fees. Refresh with `build_pearl_data.py`. |
| `data/superfund_pds_index.json` | Index of the **Superfund PDS** fee-card folder (SharePoint: `Admin ( Do Not Touch )/Superfund PDS`, 16 funds / 50 PDFs): each fund → its PDS PDF(s) + the matching `product_key`. The fee-card intake source for super/pension funds — read a fund's "Fees and costs" from its PDS to add/verify its `platform_fees.json` entry. The index (not the PDFs) lives in the repo so Brightly resolves a fund's card instantly. Refresh with `build_pds_index.py`. |

Bundled figures are **indicative** — platform fees change often. Verify against the current PDS/fee guide (named in each entry's `source`) and set `verified` before relying on any figure in an advice document. Refresh `morningstar_fees.json` by re-exporting from Morningstar and running `build_web.py`.

---

## References

- `references/scenario-schema.md` — the scenario JSON format with a worked example.
- `references/fee-methodology.md` — how each RG 97 fee category is calculated and presented (tier/cap mechanics, family grouping, cash-account treatment). Read before handling an unfamiliar fee structure.

---

## Installing on Brightly

```bash
cp -r client-fee-comparison/ ~/.openclaw/skills/client-fee-comparison/
pip3 install -r ~/.openclaw/skills/client-fee-comparison/requirements.txt
openclaw gateway restart
```

---

## Caveats (also pre-written on the workbook Notes sheet)

- Estimates based on fee schedules as at the dates shown; confirm against the current PDS before use in advice documents.
- One-year snapshot at the stated balance; fees change as balances change.
- Buy/sell spreads, brokerage and activity fees are one-off/contingent — shown as notes, not in the p.a. total.
- Cost is one factor — a s947D replacement analysis also requires benefits, features and consequences of switching.
- Insurance premiums are out of scope unless the user supplies them.

---

Brightday Australia · ABN 45 674 252 905 · Internal Use Only
