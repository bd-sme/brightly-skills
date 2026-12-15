# Insurance checks

Insurance is where the costly, non-obvious errors cluster. Work through all of
these whenever Life, TPD, or IP is in scope.

**Frame it against the business model (see brightday-context "Business model").**
Insurance is **proactively offered** to almost all clients (no upfront fee; paid by
commission) — so "insurance recommended though not enquired" is intended, not a scope
issue. The adviser deliberately recommends **generous cover, tempered by an affordable
"alternative considered"** (Strategy A + Strategy B). So a high sum insured for a
**genuine need**, shown next to the affordable alternative, is intended — **do not
hard-flag "over the target" as over-insurance**. What IS still a genuine defect: cover
for a need that does not exist (income-replacement Life with **no financial
dependant** — see check 2 and the inscalc gate), a premium+fees load that erodes the
super balance (see fees-and-affordability "affordability test"), and priority-of-
interests only where cover is genuinely over-sized/unaffordable (commission by itself
is expected).

## 0. inscalc integrity gate (check it first, if available)
If the client's inscalc results JSON is on file (`Brightly/<Client>_inscalc.json`),
read its **`validation`** block (produced by inscalc's `validate_inscalc.py`). Any
unresolved **`FAIL`** flag (an Excel error in the needs analysis, TPD income component
not matching the IP benefit period, a child age of 0, an implausible "years to leave"
input) is at least **Material** and usually blocks presentation — the sums insured are
built on bad data. Any unresolved **`CONFIRM`** flag (income-replacement Life without a
confirmed dependant; a sole-provider income-replacement decision) must appear in the SOA
as a documented adviser decision — if the SOA simply adopts the figure with no rationale,
raise it. If no `validation` block exists, apply the same logic yourself via checks 1–3
below (the gate does not replace them).

## 1. Sum insured vs the client's stated target AND the needs analysis
Reconcile the recommended sums against **both**:
- the **target the client asked for** (in the KYC — e.g. "$800,000 Life and
  TPD," "$200,000," "$1,000,000"); and
- the **needs-analysis output**.

Flag any material divergence **in either direction**:
- **Over the target**: e.g. client asked for $800k Life, SoA recommends
  $1,196,704 (adopting the higher needs method without reconciling). Over-
  insurance → more premium and commission.
- **Under the target**: e.g. client asked for $800k TPD, SoA gives $700k; or a
  sole provider's existing $500k life is cut to a $117k linked figure.
- **Sums that don't match each other**: exec summary says one number, the
  recommendation another.

The recommended figure must be explained against what the client asked for. If
you recommend more or less than requested, say why.

> **How to raise a needs-analysis divergence: prompt the adviser to justify the
> calculation — don't overrule it.** The sum insured is the adviser's calculation
> to own; the QA check's job is to *surface* it for justification, not to declare
> the number wrong. Where the recommended sum looks materially off (against the
> client's target, dependant situation, or affordability), raise a **QUERY that
> asks the adviser to justify the calculation** and confirm it isn't a
> calculator/method slip they haven't spotted. It may be a deliberate, defensible
> choice — or a genuine mistake; the prompt lets the adviser resolve it. Reserve
> **Critical** for cases that are clearly wrong on the file with no supporting
> rationale (e.g. income-replacement life cover for a client with no dependants,
> or a stale figure the KYC already corrected).

## 2. Over-/under-insurance by dependant status (adviser to justify)
- **No dependants** (single, no children, self-supporting partner) → income
  replacement in a *life* policy is generally inappropriate; the tailored figure is
  debts + funeral (Capital Needs), not DIME with income replacement. A large DIME
  life sum here reads as over-insurance — **prompt the adviser to justify the
  method and the figure** (per the note above). Watch the rationale that says it
  protects "your family" when there is none.
  **Brightday standard (2026-10-19):** for a single client with no dependants the
  flat 5 years of income replacement sits in **TPD only**; Life carries no income
  replacement of its own but is lifted to the TPD sum because linked TPD cannot
  exceed Life. A Life figure equal to TPD with the linked-structure explanation is
  correct, not over-insurance; flag it only if the SOA presents the uplifted Life
  as an income-replacement need.
- **Dependants present** (partner not self-supporting, dependent children) →
  income replacement / a larger life sum is legitimate.
- **Sole provider** → be very cautious about *reducing* life cover. Cutting a
  sole provider's cover sharply (e.g. via a "0 years income to leave" input in
  the fact-finder) needs explicit confirmation the client understands and intends
  it, and a clear view of what the dependants would receive.

## 3. IP benefit period ↔ TPD income component (check every time)
Rule: the TPD sum includes an income-replacement component ("income × years to
retirement") **unless IP runs to age 65**, in which case that component is
correctly zeroed. So:
- IP to age 65 → TPD income component = 0 is correct.
- IP 2 years / 5 years → TPD must include the income gap; if the TPD calc still
  shows income = 0, TPD is materially understated (client under-insured for
  permanent disability). Flag as Critical.
Also flag any rationale calling a 2-year benefit period "long-term protection."

## 4. Linked Life/TPD + honest rationale
If TPD is a linked extension of Life, Life ≥ TPD, so Life may be uplifted above
its assessed need. Legitimate — but the SoA must **say that's why**, not claim
the uplifted life figure came from the calculator (see known-template-defects #4,
#5). Confirm the Life Buy-Back is recommended.

## 5. Health disclosures & underwriting (high value)
Cross-check the KYC health disclosures against the SoA and the quote:
- **Smoker / vaper** — must be disclosed and the premium must reflect it. A quote
  that doesn't mention vaping/smoking, or that looks too cheap for the sums, is
  probably on the wrong rating.
- **Height/weight (BMI)** — an obese BMI affects underwriting/premium; check it's
  reflected.
- **Pre-existing conditions** (e.g. cranial/spinal surgery, disc on spinal cord)
  — very likely to bring **loadings, exclusions, or decline**, often on the
  client's *most probable claim* (e.g. a spinal exclusion on TPD/IP). The SoA
  should: (a) flag this squarely; (b) mark the quoted premium **indicative /
  pre-underwriting**; (c) instruct the client **not to cancel or reduce existing
  cover until the new policy is accepted on acceptable terms and compared** to
  what they hold; and (d) weigh whether replacing valuable **auto-accept default
  cover** with underwritten cover that may exclude the key risk is actually in
  the client's interest.
- **Opioids / other flagged disclosures** — if the KYC asks to confirm whether a
  disclosure needs further underwriting handling, the SoA/file should address it
  (duty of disclosure).

## 6. Replacement of existing cover
- Don't-cancel-until-in-force must be stated (and prominent where health makes
  underwriting risky).
- Disclose definition changes (e.g. own → any occupation; loss of ancillary
  benefits); TPD held in super is generally "any occupation."
- Don't "replace" cover that doesn't exist (no existing IP; only a small default
  TPD).
- You cannot fund an **external / non-super** policy's premiums from super via
  rollover, and never a **spouse's** policy from the client's super.

## 7. In-super consequences
- TPD/death benefit paid **before preservation age (60)** can carry a taxable
  component (relevant for younger clients claiming TPD).
- Any-occupation TPD definition in super (narrower than own-occupation).
- IP in super subject to a condition of release; some ancillary benefits lost.

## 8. Scope discipline
Only recommend what's in scope. If IP is declined and trauma is out, they must
not appear as recommendations, premium lines, or heading fragments (see
known-template-defects #7). Give the **correct reason** for any exclusion (match
the KYC — e.g. "not discussed" vs "cost preference").

## 9. Feature score vs premium ("best available")
When comparing insurers, cheapest ≠ best. If the recommended policy is the
cheapest but scores **lowest** (or well below a close-priced alternative — e.g. a
77 vs 94 on a ~$200/yr difference), "cheaper without significant detriment" is a
stretch — justify the quality trade-off, especially for a client with health
issues buying long-dated cover. If the recommended insurer is both cheapest **and**
highest-featured, say so (it's a clean justification).

## 10. Waiting/benefit period vs circumstances
- Waiting period vs accrued sick leave and cash buffer (a 30-day wait with 0 sick
  leave and negligible savings is an unfunded gap).
- Benefit period vs the client's actual retirement age (IP to 65 while planning
  to work to 67/70 leaves a gap).
