# Brightday context (products, tiers, methods, fees)

Background so the checks land in the right frame. Confirm against current SOP —
products, caps and rates change.

## Business model — what is INTENDED (do not flag) vs a genuine defect
Read this first. Several things that look like "findings" are Brightday's model
working as designed — flagging them is noise (the same mistake as flagging High
Conviction). Judge each finding against this:

- **"Price sensitive" does not mean recommend cheaper.** Clients who baulk at cost
  simply have not been shown enough **value** yet — a gap to fix *in the SOA*, not a
  reason to downgrade. All clients will pay more for advice they can see the value
  in. So a fee step-up is expected; the finding is a **weak/generic value narrative**,
  and the fix is a stronger, client-specific long-term-benefit case — never "recommend
  a cheaper option". Do NOT flag "recommended more expensive than the current fund".
- **Investments = Pearl via MDA (Pearl X) or Pearl Lite — a licensee/AFSL choice.**
  Pearl is the preferred house and the AFSL does not want advisers hand-picking
  investments (they are advisers, not investment specialists). Almost every client is
  moved to something dearer than their current fund — intended. Do NOT flag "should be
  in a cheaper / non-Pearl option"; DO require the value to be articulated. Pearl Lite
  is the lower-cost option *within* the same house.
- **Insurance is proactively offered to almost all clients** (Brightday asks; no
  upfront fee; paid by commission after the work). "Insurance recommended though the
  client didn't enquire" is the model, not a scope anomaly. The adviser is very
  compliance-conscious and deliberately recommends **generous cover, tempered by an
  affordable "alternative considered"** (this is exactly the inscalc Strategy A
  Comprehensive + Strategy B Price-Sensitive Alternative). So a high sum insured for a
  **genuine need**, shown alongside the affordable alternative, is intended — do NOT
  hard-flag it as over-insurance. **Still a genuine defect:** cover for a need that
  does not exist (e.g. income-replacement Life for a client with no financial
  dependants), and a premium+fees load that sends the super balance backwards.
- **Scope is adviser-driven, not a default.** Trauma, personal investments, salary
  sacrifice, cash flow and budgeting are *usually* out of scope (clients won't pay an
  out-of-pocket fee for them) — but the adviser can bring any of them IN via the KYC /
  conversation notes, **provided the additional fee is raised and agreed in the scoping
  discussion**. Do NOT flag a legitimate scope-out. DO check: a scoped-**in** area is
  actually addressed AND the file shows the fee was raised and agreed; scope-**out**
  wording is the honest neutral form, not "you declined".
- **No adviser signature on advice documents — by design.** The SOA, ROA and the
  Authority to Proceed carry the **client's** signature only; the adviser signature
  block was removed deliberately (a remnant of older templates, no longer required).
  Do NOT flag a missing adviser signature, signature block, signature line or adviser
  signing date, and never suggest adding one. Blank **client** signature/date fields
  in a draft are also expected (A2 already treats them as layout). Still a genuine
  defect: the client's own signature/acceptance section missing altogether.

## Licensee / platform
- Advice is issued under **Banyan Securities Pty Ltd** (AFSL) via **Brightday
  Australia** (CAR); adviser typically **Thomas Strmecki**, with provisional
  adviser **Patrick (Pat) Gray** conducting KYC under **Scott Brouwer**'s
  supervision. Confirm the authorship/licensee block matches.
- Platform: **DASH Super Simplifier**. Rollover from the client's current fund
  (industry/retail) into DASH.

## Investment products (Pearl)
**Model names in client documents:** only **Pearl Lite**, **Pearl X** and **Pearl Plus**. SAA / DAA are DASH and fact-sheet labels (Pearl X (SAA) = Pearl Lite; Pearl X (DAA) = Pearl X) and must never appear in an SOA, ROA or OFA (Brightday, 2026-11-06; qacheck `E4` flags them).

- **Pearl X** (DASH/fact-sheet label "Pearl X (DAA)") — Dynamic Asset Allocation, run as a **Managed Discretionary
  Account (MDA)**: the investment manager makes changes without per-change client
  approval. Higher fee (adds MDA management ~0.55% + provider fee).
- **Pearl Lite** (DASH/fact-sheet label "Pearl X (SAA)") — Strategic Asset Allocation, **non-MDA**: changes need
  client approval. Cheaper (no MDA management fee). Pearl Lite carries a
  **0.30% p.a. investment management fee**. An additional **0.11% rebalance fee**
  may apply per rebalance event — it is *conditional* (the investment manager
  chooses whether to charge it) and *optional* for the client (they may opt out
  of the rebalance being performed, documented via a Record of Advice). Not every
  rebalance will attract this fee, and it should not be presented as a fixed
  ongoing cost; it is a per-event charge subject to the manager's discretion and
  client consent.
- **Pearl Plus** — a middle tier; product-selection logic tends to indicate Pearl
  Plus for balances over ~$70k with no cost sensitivity, but an **adviser
  override to Pearl X** is common and must be documented.
- If a SoA says "MDA" but the fee table shows no MDA management/provider line
  (or vice versa), the product identity is inconsistent — flag.

## Risk tiers / sleeves
- **High Growth** ≈ 90% growth / 10% defensive (the five-tier framework tops out
  here).
- **High Conviction** is the **same risk profile as High Growth** — the same risk.
  It is just the template/model wording for High Growth (built as a ~98/2
  high-conviction construction). It is **not** a higher or more aggressive tier.
- So "assessed High Growth, recommended High Conviction" is the **same profile
  recommended to the client** — it is not an override, not a mismatch, and needs
  no justification. **Do not flag the naming.** The only real risk-profile check is
  a genuine mismatch to a *different* tier (e.g. Balanced, Moderate) — see
  `risk-profile-and-scope-checks.md`.

## Insurance needs-analysis methods (from the fact-finder xlsx / SoA)
- **Life** is shown two ways:
  - *Method 1 — DIME*: Debts + (Income × PV factor) + Mortgage + Expenses
    (funeral + debts [+ "child-raising costs" template text]), less existing
    cover + super + savings.
  - *Method 2 — Capital Needs*: immediate costs (mortgage + debts + funeral) +
    capitalised income gap (client after-tax − partner after-tax), less existing.
  - The two can differ hugely. Income replacement only belongs where there are
    **dependants**. For a single client with no dependants, DIME's income
    component is inappropriate; Method 2 (which finds no income gap) is the
    tailored figure.
- **TPD** — needs checklist: (Income × years to retirement, **zero if IP runs to
  age 65**) + mortgage + debts + medical/modifications (~$90k standard), less
  existing TPD + savings.
- **IP** — 70% of gross income as the monthly benefit; waiting period tied to
  accrued sick leave; benefit period usually to age 65.
- The xlsx "Insurance Inputs" sheet holds the drivers — notably **"Years of
  income to leave your family"** (0 zeroes out income replacement) and **weeks of
  sick leave accrued** (0 means a short waiting period is unfunded). Check these
  inputs make sense for the client's actual situation.

## Linked Life/TPD
TPD is usually written as an **extension of Life**, so Life must be ≥ TPD. If the
TPD need exceeds the assessed life need, Life is uplifted to match — that is
legitimate, but the rationale must say so (not "the calculator chose it"). A Life
**Buy-Back** should accompany it so a TPD claim doesn't extinguish Life.

## Fees
- **Upfront**: 3.3% of balance, **capped at $4,950 for balances over $150,000**.
  Below $150k it is an uncapped 3.3% (e.g. $125k → $4,125; $148,931 → $4,914.72;
  $161,696 → capped $4,950). Check the cap is applied correctly for the balance.
- **Ongoing**: 1.1% p.a. (1.0% + GST), often capped at $10,000 p.a.
- **All-in** on a Pearl X MDA is typically ~2.6–2.8% p.a. (platform admin ~0.35%
  + expense recovery ~0.03% + investment/ICR ~0.55–0.59% + MDA management ~0.55%
  + MDA provider ~0.03% + adviser 1.1%). This is a large step-up from a low-cost
  industry fund and needs a value-for-money justification, especially for small
  balances or clients with no contributions.
- **Insurance commission** is permitted and must be disclosed (LIF caps 66%
  upfront / 22% ongoing). Note it, and note the sharper priority-of-interests
  question where a large commission coincides with over-insurance or strained
  affordability.

## Scope pattern
Typical scope: super platform/investment review + personal insurance (some subset
of Life/TPD/IP; trauma usually out) + estate planning limited to a binding
non-lapsing beneficiary nomination. Contributions, debt/cash-flow and personal
investments are usually out. The SoA must not recommend outside the agreed scope,
and scope-out clauses must reflect the client's actual instructions.
