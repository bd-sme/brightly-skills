# Fee calculation methodology

How each RG 97 category is computed, and the conventions the output follows. These mirror how WealthSolver and ProductRex present fees, so advisers can drop the output into an SoA.

## Administration fees and costs

- **Tiered % fees are marginal**: each tier's rate applies only to the balance slice inside that tier, like income tax brackets. A $600k balance on "0.30% to $250k, 0.20% to $500k, 0.10% to $1m" pays 250,000×0.30% + 250,000×0.20% + 100,000×0.10% = $750 + $500 + $100 = $1,350.
- Balance **above the last tier ceiling is uncharged** unless the schedule has an uncapped final tier (`up_to: null`).
- Apply `admin_fee_max_pa` (dollar cap, common in industry funds: "0.10% capped at $350") and `admin_fee_min_pa` after summing tiers.
- **Fixed account fees** ($/week or $/year) and **expense recovery / trustee / ORFR levies** are administration costs — include them; they're the most commonly missed fees.
- **A partial `custom_fees` block is the other way admin fees go missing**: it must always set `admin_tiers` explicitly — `resolve_product()` refuses one that doesn't, even if `fixed_fee_pa` is set (a real production incident: a scenario-builder hardcoded `fixed_fee_pa: 0` and never set `admin_tiers`, silently dropping a Rest Super account's entire ~$537 admin fee and defaulting its investment fee to an unrelated flat guess instead of the fund's real ICR). Rest, AustralianSuper and most other industry funds already have a real entry in `data/platform_fees.json`; reference the fund by its `product` key (an unrecognised key's error names the closest real match, and `calc_fees.find_product_key()` can resolve common abbreviations like "REST" programmatically) rather than rebuilding it as `custom_fees`.
- **Family grouping**: where a platform aggregates linked accounts, compute the tiered fee on the combined balance, then apportion pro-rata by account balance. Only group accounts the user says are linked.

## Investment fees and costs

- Weight each option's ICR by its allocation of the **invested** (non-cash) balance.
- ICR = the PDS "investment fees and costs" figure, which includes performance fees.
- Bundled Morningstar data uses TCR (prospective total cost) where available — a good ICR proxy — but falls back to the bare management fee for ~2% of funds and all ETFs; management fees can understate full RG 97 costs by the indirect/performance component. Each entry's `fee_basis` says which was used; prefer the PDS figure when the comparison is close.
- Cash carries no ICR; some platforms retain a margin on cash — that's an administration cost (`cash_margin_pct`).

## Transaction costs

- The PDS "transaction costs" figure, weighted like ICRs. Keep it a separate row — RG 97 discloses it separately.
- Buy/sell spreads are contingent one-offs: footnote, never in p.a. totals.

## Adviser service fees

- Ongoing: fixed $ p.a. + % of balance, shown as its own category (product fees vs advice fees must be distinguishable in an SoA).
- Initial/one-off fees: report separately, never blended into the p.a. comparison.

## Managed account / MDA layer

Some recommended products sit inside a managed discretionary account (e.g. DASH Investment Services). Its fees are a separate layer from the platform:

- **MDA Administration Fee** — usually a flat $ p.a.
- **MDA Provider Fee** — % of balance.
- **MDA Management Fee** — % of balance; this is the model-portfolio management fee and depends on the chosen portfolio, so it is supplied per account (`mda.management_pct`).

The MDA total is **included** in the ongoing product Total. A product with no MDA shows "Service Not Provided" in that section.

## Transaction / activity fees

Brokerage, switch fees and buy/sell costs are shown under a **Transaction Fees** section for transparency but are **excluded from the ongoing Total** — they are contingent one-offs, consistent with the buy/sell-spread treatment above. Supply them via `activity_fees`; Buy/Sell defaults to the disclosed investment transaction cost when not given.

## SOA comparison layout

Output uses the Brightday Statement of Advice fee-table layout (Status / Product / Balance header, then Transaction Fees, Ongoing Fees, an optional Managed Account section, a Total, then the ongoing adviser service fee shown separately). The **Total** is the ongoing product cost = platform administration + investment (ICR) + managed account; it excludes contingent transaction fees and excludes adviser service fees (which are disclosed on their own line). `scripts/soa_layout.py` builds this row model; both the Word and Excel builders render from it so they stay identical.

## Presentation conventions

- One-year basis at the stated balance; both $ and % p.a. for every category.
- Current product in the first column, recommended after.
- Round dollars to cents in tables, whole dollars in chat summaries.
- Always show data as-at dates and verification status — an unverified fee table presented as current is worse than no comparison.

## Partial rollover — fees on the retained balance

When the recommendation is a **partial rollover** — the client keeps their current fund open with a residual balance to preserve an existing insurance arrangement, and only the rest moves to the recommended platform — the retained balance keeps incurring the current fund's fees. An honest recommended cost must include them (on a small balance the flat weekly account fee dominates, so keeping the fund open typically costs ~$100+ p.a. in admin alone, before insurance premiums).

Set `partial_rollover` on the scenario (see the schema reference). The engine retains **`max($10,000, balance left behind)`** in the current fund — a $10k floor sized to cover roughly a year of premiums plus admin so the account isn't closed — capped at the fund's balance, then: carves that amount out of the recommended platform, and adds it back as a residual account (the current fund at the retained balance, its own fee schedule, no adviser fee) folded into the **recommended** column. Both columns reconcile to the same total balance. This deliberately mirrors the SOA holdings table's `invested = balance − retention` split so the fee table and holdings table agree. A full rollover (no `partial_rollover`) is unchanged — the whole balance moves and the current fund goes to $0.

## Scope: Accumulation accounts only

The fee engine only compares **Accumulation** super/pension accounts. A fund is Accumulation if its Fact Finder "Fund Type" cell reads Accumulation or is blank; anything else (Defined Benefit, Insurance Only, Pension, etc.) is excluded automatically by `calc_fees.is_accumulation()` — its balance is never counted and no fee line is generated for it. This isn't optional: Defined Benefit and Insurance Only arrangements don't have a comparable "ongoing product fee" the way an Accumulation account does (Defined Benefit fees fund a promised benefit, not an account balance; Insurance Only funds carry premiums, not investment/admin fees on a balance), so including them in a $ or % fee comparison would misstate the numbers. Excluded accounts are reported — in the CLI output, and as a caveat in the Word/Excel deliverables — rather than silently dropped, so the adviser can see what was left out and why.

## What this deliberately excludes

Insurance premiums (unless supplied), Centrelink/tax effects, exit/CGT costs of switching, and performance differences. Say so when presenting — cost comparison is necessary but not sufficient for a switch recommendation.
