# Features & Benefits taxonomy

The features comparison uses the **ProductRex Platform Features** taxonomy (the tool Brightday already uses for product research), so the skill's output lines up with the SOA's feature disclosure. The taxonomy and all feature sets live in the **features bank** `data/platform_features.json` (managed with `scripts/manage_features_bank.py`). Feature sets usually share the same keys as `platform_fees.json` by convention, but resolution is **independent** (2026-09-01) — a fund is matched against the features bank by its own name/label first, falling back to the fee-side key only as a secondary path (see `features_layout.find_features_key`) — so when both the current and recommended products are banked (in either file, independently of the other) the comparison populates automatically. The DASH set is bundled and authoritative; other platforms are added the first time they're needed (from a ProductRex output or the platform's PDS) and reused thereafter.

## Categories (ProductRex)

1. **Basic Features** — type of fund (industry/retail), structure (mastertrust/wrap), contribution acceptance, spousal splitting, account-based & TTR pension, transfer-to-pension mechanics, death benefit nomination types, switch frequency, types of investments available (incl. managed accounts), family fee aggregation, adviser-service-fee deduction.
2. **Client Management** — online/AML application, digital consent, third-party authority, client portal & app (login, valuations, transactions, reports), document library.
3. **Adviser Tools** — adviser-service-fee methods (flat/percentage/tiered), goals & review dates, risk-profile & target-allocation linking, modelling-tool integrations, bulk RoA generation, planning-software integrations.
4. **Cashflow Management** — cash account behaviour, deposit methods (BPAY), regular deposit/pension payment options.
5. **Investments** — asset-allocation & income analysis, CGT method choice (FIFO/LIFO/max/min gain), custom exclusions & substitutions, on-platform model portfolios & bulk rebalancing, term deposits, ASX/Cboe access, alternatives, available term-deposit providers.

## Rules

- **Rely on the bank first.** If both products are in `data/platform_features.json`, use it. The DASH set is authoritative (refresh with `manage_features_bank.py import-dash <ProductRex.docx>`).
- **A new platform is sourced from its own PDS / product guide / ProductRex output** — never from general knowledge — then written back to the bank (`manage_features_bank.py set-platform`). Record the document in the entry's `source`.
- **A single row missing from an otherwise-banked platform** renders as **"Not stated — confirm against PDS"** — a genuinely softer signal than a whole missing product (below); do not guess a value.
- **A whole product with no bank entry at all (2026-09-01)** renders every row as a hard `[FLAG: ... features unavailable ...]` marker, not the soft "Not stated" default — fetch its PDS/product guide and bank it (`set-platform`) before the row can read as anything else. The section header also carries a `⚠` flag naming the fund. Never let an un-fetched product quietly read as if it had simply been checked and found blank.
- **A member-direct fund** (the member deals with the platform directly — no adviser servicing/tools at all) reads **"Not applicable (member-direct fund)"** on every Adviser Tools row, on whichever side applies — set `"member_direct": true` on the bank entry (or `current_member_direct`/`recommended_member_direct: true` in the scenario's `features` override). This is a stronger, different claim from "not stated": it says the feature genuinely doesn't exist for this fund, not merely that nobody's checked yet.
- Keep values short and factual (Yes / No / a short list), matching how ProductRex phrases them, so the two columns are directly comparable.
- **Monthly currency check:** on the first skill run each month run `manage_features_bank.py check --stamp`; re-verify flagged (stale / post-1-July) platforms against the current PDS and commit the refreshed bank.
- This comparison supports the s947D replacement test (benefits, features and consequences of switching) alongside the fee comparison — it is not a recommendation on its own.
