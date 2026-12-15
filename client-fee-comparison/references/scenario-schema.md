# Scenario JSON schema

A scenario is a set of **columns** (e.g. "Current", "Proposed") each holding one or more **accounts**. The first column is the baseline that deltas are measured against.

```json
{
  "client": "Avery Galloway",
  "columns": [
    {
      "label": "Current — ART Super",
      "accounts": [
        {
          "product": "art_super_savings",
          "balance": 450000,
          "investments": [
            {"name": "Balanced", "weight": 1.0, "icr_pct": 0.0058, "txn_pct": 0.0007}
          ],
          "cash_pct": 0.0,
          "adviser_fees": {"ongoing_pct": 0.0, "ongoing_fixed": 0, "initial": 0}
        }
      ]
    },
    {
      "label": "Proposed — DASH Super Simplifier",
      "accounts": [
        {
          "product": "dash_super_simplifier",
          "balance": 450000,
          "investments": [
            {"name": "High Growth portfolio", "weight": 1.0, "icr_pct": 0.0041}
          ],
          "cash_pct": 0.0,
          "activity_fees": {"brokerage_pct": 0.001, "switch_fixed": 14.19, "buysell_pct": 0.0001},
          "mda": {"name": "DASH Investment Services", "admin_fixed_pa": 120, "provider_pct": 0.0003, "management_pct": 0.0055},
          "adviser_fees": {"ongoing_pct": 0.011, "ongoing_fixed": 0, "initial": 3300}
        }
      ]
    }
  ]
}
```

Optional fields `pct_dp` (top level, default 2) sets the decimal places shown on percentages in the outputs.

## Optional `partial_rollover` block (retain a balance for insurance)

Set this **only when the recommendation is a partial rollover** — i.e. the client keeps their current fund open with a residual balance so an existing insurance arrangement isn't lost, and only the rest moves to the recommended platform.

```json
"partial_rollover": { "retention_floor": 10000, "balance_left_behind": 15000 }
```

- Both fields are optional. `"partial_rollover": true` is also accepted and uses the defaults.
- The engine retains **`max(retention_floor, balance_left_behind)`** in the current fund, capped at the fund's actual balance. `retention_floor` defaults to `$10,000` — enough to cover roughly a year of insurance premiums plus admin so the account isn't closed. Give `balance_left_behind` when the adviser is leaving a specific larger amount.
- Supply the **recommended platform account at the full pre-rollover balance** (usually the same as the current fund's balance). The engine carves the retention out of it and adds the residual back automatically — so you don't split the balance yourself.

The engine then: reduces the recommended platform's balance by the retained amount, and appends a residual account (a copy of the current fund at the retained balance, using that fund's own fee schedule, no adviser fee) to the **recommended** column. Both columns still reconcile to the same total balance, and the recommended cost now includes the fees the client keeps paying in the retained fund (the flat weekly account fee dominates on a small balance — that's the real cost of keeping it open). A caveat naming the retained amount and its fee is added to the Word and Excel outputs. This mirrors the SOA holdings table's `invested = balance − retention` split so the two reconcile.

## Optional `features` block (features & benefits comparison)

The Features & Benefits comparison (Step 4b) is usually **automatic** — both sides come from the features bank `data/platform_features.json`. Each side is resolved independently of the fee side (2026-09-01): primarily by matching the column's own fund name (an account `name`, else the fund name parsed from the column `label`) directly against the features bank, falling back to the account's fee-side `product` key only if that also happens to be a features-bank key. A fund missing from `platform_fees.json` but present in `platform_features.json` (or vice versa) still resolves correctly on whichever side has it — see `features_layout.find_features_key`. Only add a top-level `features` block to **override** labels or to supply values inline for a platform not yet banked (e.g. one you just fetched from a PDS before writing it back with `manage_features_bank.py set-platform`).

```json
"features": {
  "current_label": "HUB24 Super",
  "recommended_label": "DASH Super Simplifier",
  "current": {
    "Type Of Fund": {"value": "Retail", "source": "HUB24 Super PDS Jun 2025, p.4"},
    "Types of investments available": {"value": "ETFs; Managed funds; ASX shares; Term deposits", "source": "HUB24 Super IDPS Guide, p.11"},
    "Family fee aggregation is available": {"value": "Yes", "source": "HUB24 Super Fees & Costs Guide, p.7"}
  },
  "focus": ["Type Of Fund", "Types of investments available", "Family fee aggregation is available"]
}
```

- Keys under `current` must match the ProductRex feature names (see `references/features-taxonomy.md`). Any feature you omit renders as "Not stated — confirm against PDS" — never guess.
- **Always supply `source` on an override value** (as in the example above). A bare value (`"Yes"` instead of `{"value": "Yes", "source": "..."}`) or a dict missing `source` renders with an explicit "⚠ supplied inline — not independently verified" citation instead of silently borrowing the platform's overall PDS source — so a value typed in without checking the document is always visibly distinguishable from one that was actually fetched and cited. If you don't have a real source, leave the feature out (it renders "Not stated") rather than supply an unsourced guess.
- `recommended_label` is optional (defaults to the bundled platform name).
- `focus` (optional) limits the table to the listed feature rows; omit it to show the full taxonomy.

## Field notes

- `product` — a key from `data/platform_fees.json`. **Check the known-products list before reaching for `custom_fees`** — most industry funds and platforms are already there (Rest, AustralianSuper, Aware, Cbus, HESTA, HUB24, Netwealth, etc.), just not always under the exact name a Fact Finder cell uses (e.g. a Fact Finder "REST" or "Rest" both mean `rest_super_accum`). A typo'd or unrecognised key raises an error naming the closest real matches — read it, it's usually the fund you meant. For a product genuinely not in the file, either add it there (preferred — it's then verified once and reused) or supply `custom_fees` inline (same schema as a product entry, see below).
- `custom_fees` — same schema as a `data/platform_fees.json` product entry (`admin_tiers`, `fixed_fee_pa`, `default_icr_pct`, etc.), supplied inline instead of a `product` key. **Must always include `admin_tiers` explicitly** — omitting it raises an error rather than silently producing a $0 (or flat-fee-only) administration fee. This is deliberately NOT relaxed just because `fixed_fee_pa` is set: a real production bug was a scenario-builder that set `fixed_fee_pa: 0` (a real value, not an omission) while never setting `admin_tiers` at all, which understated a fund's admin fee by hundreds of dollars with no error. If a product genuinely charges no tiered admin fee, say so explicitly: `"admin_tiers": [{"up_to": null, "rate": 0}]`. Every other field (`fixed_fee_pa`, `expense_recovery_pct`, `min_cash_pct`, etc.) still defaults to 0 when omitted, since those are legitimately nil for many products.
- `account_type` — optional. The Fact Finder's "Fund Type (Accumulation/Defined Benefit)" value for this fund, verbatim. **Any account whose `account_type` is not Accumulation is excluded from the fee comparison entirely** — its balance is not counted, no fee lines are generated for it, and it's listed in a caveat in both the Word and Excel output ("Excluded from this fee comparison — not an Accumulation account…"). Omit the field (or leave it blank) for a normal Accumulation account — it defaults to included, matching the Fact Finder's blank-cell convention. This applies to Defined Benefit, Insurance Only, Pension and any other non-Accumulation fund; use `calc_fees.is_accumulation(account)` if scripting against the engine directly.
- `investments` — weights must sum to 1.0 **excluding** cash; `cash_pct` is carved out of the balance first, and cash carries no ICR. Omit `investments` to use the product's default (flagship option) ICR — the calculator flags this assumption.
- Holdings can be given by code instead of explicit fees: `{"ticker": "VAS", "weight": 0.4}` or `{"code": "PIM5565AU", "weight": 0.5}` pulls fees from the bundled tables. Super/pension options without an APIR code (most industry and public-sector fund options) can be given by their exact Morningstar Super Screener name: `{"super_option": "AustralianSuper Balanced Sup", "weight": 1.0}` (case and spacing ignored; find the name with `python scripts/super_screener.py search "australiansuper balanced"`, and pick the Sup / Pen / TTR variant that matches the account). Resolution order: explicit `icr_pct` > verified curated entry (`data/investment_fees.json`) > Morningstar bulk data (`morningstar_fees.json`, ~6,100 holdings) > Morningstar Super Screener export (~3,500 super/pension options, by APIR or `super_option`) / Morningstar ETF-LIC export (~590 ETFs, LICs and LITs, by ticker) > unverified curated entry. Unknown codes raise an error telling you to supply the PDS figure or extend a data file. The calculator records which source each holding resolved from — carry that into the workbook Notes.
- `icr_pct` / `txn_pct` — decimals (0.0058 = 0.58% p.a.). Use PDS "investment fees and costs" and "transaction costs" figures.
- `adviser_fees` — `ongoing_pct` applies to the account balance; `initial` is a one-off and reported separately from p.a. totals.
- `display_name` — optional. Overrides the product's display name in the output for this account only (used by the `partial_rollover` transform to label the retained residual "… — retained for insurance"). Does not change which fee schedule is used — that still comes from `product` / `custom_fees`.
- Multiple accounts in one column (e.g. spouse accounts on the same platform) trigger family-grouping tier aggregation where the platform supports it.
- Pension accounts: use the product's pension entry if fees differ from accumulation; otherwise the super entry is usually close — note the assumption.
- `activity_fees` — optional. Transaction/member-activity fees shown under the **Transaction Fees** section (contingent one-offs, shown for transparency but excluded from the ongoing Total). Fields: `brokerage_pct`, `brokerage_fixed`, `switch_fixed`, `switch_pct`, `buysell_pct`, `buysell_fixed`. If none are given, Buy/Sell defaults to the disclosed investment transaction cost and Brokerage/Switch show `$0.00`. May also be set on the product in `data/platform_fees.json`; the account value overrides.
- `mda` — optional. A managed-account / MDA layer (e.g. DASH Investment Services), shown as its own section and **included** in the Total. Fields: `name`, `admin_fixed_pa` (flat $), `provider_pct`, `management_pct`. Supply per account, since `management_pct` depends on the chosen model portfolio. Columns without an `mda` show "Service Not Provided" in that section; if no column has an MDA the section is omitted entirely.
- `pearl_portfolio` — optional shortcut for a DASH Pearl recommendation. Set it to a client-facing name (`"Pearl Lite High Conviction"`, `"Pearl X High Growth"`, `"Pearl Plus Balanced"`), a factsheet name (`"Pearl X (DAA) Balanced"`), or a model code (`"M0021"`) and the calculator fills `investments` (the factsheet ICR) and `mda` (management fee from the factsheet, plus the constant DASH operator admin/provider fees) from `data/dash_pearl_portfolios.json`. Explicit `investments`/`mda` you provide still take precedence. Pair it with `product: "dash_super_simplifier"` (or the relevant DASH product). **Naming:** *Pearl Lite* = Pearl X (SAA), 0.30% mgt; *Pearl X* = Pearl X (DAA), 0.55% mgt; *Pearl Plus* = 0.77% mgt.
