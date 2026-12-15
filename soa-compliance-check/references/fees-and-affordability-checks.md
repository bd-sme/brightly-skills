# Fees & affordability checks

## Fee arithmetic and the cap
- **Upfront**: 3.3% of balance, **capped at $4,950 for balances over $150,000**;
  uncapped 3.3% below. Recompute for the actual balance and check the cap was
  applied correctly (a $148,931 balance → $4,914.72, *not* $4,950; a $161,696
  balance → capped $4,950). Confirm the four sub-components sum to the total.
- **Ongoing**: 1.1% p.a. (1.0% + GST), often capped at $10,000. Confirm the % and
  dollar figure reconcile and that the SoA and any OFA agree.
- **All-in ongoing**: total platform admin + expense recovery + investment/ICR +
  MDA management + MDA provider + adviser fee. Express as a % of balance. Pearl X
  MDA is typically ~2.6–2.8%.
- **Pearl Lite all-in**: platform admin (~0.35%) + expense recovery (~0.03%) +
  investment management (**0.30%**) + adviser fee (1.1%) ≈ **~1.78% p.a.**
  (no MDA management or provider fees). An additional **0.11% rebalance fee**
  may apply per rebalance event: it is *conditional* on the investment manager
  electing to charge it and *optional* for the client (they can opt out of the
  rebalance via a Record of Advice). Rebalances are not expected to occur more
  than quarterly, so the worst-case annual rebalance cost is **~0.44%** (4 ×
  0.11%), giving a realistic all-in ceiling of **~2.22% p.a.** For affordability
  purposes, use ~1.78% as the base and ~2.22% as the stress case. Flag in the
  SoA if this fee is presented as a fixed ongoing cost rather than a per-event
  conditional charge.

## Value for money — the fix is a stronger value case, NOT a cheaper recommendation
The Pearl / MDA move to something dearer than the client's current fund is the
**intended model** (Pearl is the licensee's house choice; see brightday-context
"Business model"). So the finding is **never** "recommend cheaper / non-Pearl" — it is
that the SOA has not **articulated the value** well enough. "Price sensitivity" is a
value-perception gap to close *in the document*.
- **The check is: does the SOA make a specific, client-tailored long-term-benefit
  case** for the recommended structure — tied to *this* client's growth goal, the
  limitations of their current fund, and what the Pearl/MDA structure does for them?
  A **generic or boilerplate** value story behind a ~2.6–2.8% all-in cost (or ~1.78%
  Pearl Lite) is the defect — flag it as a **value-articulation gap**, and the fix is
  to strengthen the narrative, not to downgrade the recommendation.
- **Do not misrepresent the client's attitude.** Justifying the cost with "you are
  comfortable paying higher fees" when the file records the client as fee-conscious is
  a **faithfulness** error — replace it with the genuine value case, don't assert an
  attitude the file contradicts.
- Pearl Lite is the lower-cost option *within* the house; recommend it where genuinely
  appropriate, but recommending the dearer MDA is not itself a defect.

## The affordability test (best interests)
Compute, per year:
- **Out**: insurance premium (after rebate) + upfront advice fee (year 1) +
  ongoing advice fee + platform/investment/MDA fees.
- **In**: contributions — SG (12% of salary) + any salary sacrifice, less 15%
  contributions tax.
- Against the **balance**.

Flag hard when premium + fees consume most/all of the net contributions, or the
balance goes backwards (especially year 1 with the upfront fee). As a rule of
thumb, flag when the **after-rebate premium alone exceeds ~50% of net
contributions**, or **premium + all ongoing fees exceed net contributions** (the
balance erodes year on year). This defeats a "maximise my super" goal. The concern
is **most acute** when the client:
- is **unemployed or being made redundant** (no contributions to offset — fees
  and premiums erode a static, sole asset);
- has a **small balance** carrying a large upfront fee and ~2.7% ongoing;
- is paying a large **upfront fee + insurance commission** to the licensee while
  the recommendation strains affordability (sharpens the priority-of-interests
  duty).

Where the premium is high because of **loadings** (smoker/vaper/pre-existing
condition), factor that into the affordability picture and the "affordable cover"
framing the client asked for.

## Cost comparison & projection integrity
- **Current-vs-proposed cost comparison must be all-in (RG97).** If the SoA
  compares the current fund's cost against the recommended product's cost, the
  comparison **must include the ongoing adviser fee** on the recommended side (and
  any MDA fees) — not just platform/product costs. A table showing e.g. "$411 vs
  $422" while omitting a ~$470 adviser fee understates the switch (~$411 vs ~$891
  all-in). **Material.**
- **Projection fee assumption must be the real all-in rate.** Retirement/balance
  projections that assume a flat "1% p.a. fee" while the client's actual all-in
  cost is ~2–2.8% materially understate the fee drag. Flag unless the projection
  uses the real rate, or clearly discloses the excluded fees and shows the effect
  at the real rate. Also check the scenario columns are labelled correctly
  (investment return vs inflation).

## Framing
- If the recommendation **increases** total insurance cost, don't describe it as
  "reducing costs" — at most it shifts cost from after-tax cash into pre-tax
  super. Say that honestly.
- Insurance commission (LIF 66%/22%) is permitted and disclosed; note it, and
  note when a large commission coincides with over-insurance beyond the client's
  requested sum.

## OFA (if provided)
- Consent/anniversary dates internally consistent (Reference Date, consent
  expiry = set days later, end date).
- OFA fee equals the SoA ongoing-fee disclosure (%, dollar, monthly).
- Services listed are genuine and deliverable (DBFO/FDS — fee must map to
  services actually provided).
- Adviser/AR/CAR/AFSL block correct.
