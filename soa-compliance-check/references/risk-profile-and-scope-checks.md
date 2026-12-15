# Risk profile, adviser overrides, scope & consistency

## Risk profile vs recommended model — the fit question
The KYC records an **assessed risk profile** and, separately, a **recommended
model/sleeve**. Map the model to its risk profile *before* judging fit.

**"High Conviction" and "High Growth" are the same risk profile — the same risk.**
High Conviction is simply a **portfolio/investment option the adviser selects for
appropriate clients**, just like any other Pearl model — it carries the High Growth
profile. Recommending High Conviction for a High-Growth-assessed client is **not**
an override, an up-tier, "more aggressive," a horizon issue, or a decline question,
and needs no special justification beyond being the adviser's chosen option for
that client. **Do not flag it, in any form.** The name appearing two ways ("High
Growth" / "High Conviction") for the same recommendation is not a defect — treat
them as interchangeable.

The **only** risk-profile fit check is a **genuine mismatch to a different tier** —
the recommended model's risk profile is *actually different* from the assessed
profile (e.g. a **Balanced** client put in a High Growth / High Conviction model,
or a High Growth client dropped into a Moderate / Conservative model). That needs
an explicit, justified override in the SoA. Recommending within the same profile
(which High Growth ↔ High Conviction is) does not. Separately, if the KYC records
that the client explicitly declined a *specific recommended product* the SoA must
respect that — but High Growth vs High Conviction is not such a choice, since they
are the same profile.

## Allocation vs model vs tolerance
- Reconcile three things: the **assessed profile label**, the **model target**,
  and the **actual recommended holdings** (growth/defensive split).
- The stated tolerance is **±12%** per asset class (raised from ±10%). If a
  subtotal variance exceeds ±12% while the note says "within expectations," that's
  a contradiction — flag. A variance within ±12% (e.g. the ~−10.85% High
  Conviction case) is **within tolerance** and not a finding (see
  known-template-defects #1).
- A "High Growth" label on a ~98% "High Conviction" model is **expected and
  correct** (High Conviction is the ~98/2 construction of the High Growth
  profile) — do **not** flag the name. Only flag when the **actual recommended
  holdings** sit well off the model's *own* target, or the tolerance note
  contradicts the real variance (below).

## Scope integrity
- Build the **agreed scope** from the KYC (in and out). The SoA's Scope and
  Advice Limitations must match it.
- **No recommendation outside the agreed scope** — a product scoped out must not
  appear as a recommendation, premium line, sum insured, or heading fragment.
- **Scope-out clauses must reflect real client instructions.** Don't let
  boilerplate assert the client declined debt/cash-flow or personal-investments
  advice if the KYC only records declines of insurance/contributions
  (known-template-defects #8). Give the correct *reason* for each exclusion.
- If a goal is in the KYC, it must be addressed or explicitly scoped out — a goal
  that appears in the goals section but is absent from the recommendations is a
  gap.
- **Scope is adviser-driven (see brightday-context "Business model").** Trauma,
  personal investments, salary sacrifice, cash flow and budgeting are *usually* out
  of scope because the client won't pay an out-of-pocket fee — this is legitimate, so
  **do not flag a scope-out itself** as a defect. But the adviser can bring any of
  them IN via the KYC / conversation notes, and scope in the SoA must match whatever
  the KYC set.
- **Scoped-IN fee check (Brightday-specific).** When one of those out-of-pocket areas
  is scoped **in**, confirm two things: (1) the SoA actually **addresses** it (not just
  lists it in scope), and (2) the file/scoping discussion shows the **fee for that
  advice was raised and agreed** with the client. A scoped-in area with no fee raised
  and agreed, or listed in scope but not addressed, is a genuine finding.

## KYC ↔ SoA faithfulness (fact check)
Reconcile every asserted client fact against the KYC + spreadsheet: names,
partner, dependants (ages, dependency, cohabitation), fund and balance, income
and occupation, existing cover amounts, target sums, waiting/benefit periods,
risk profile, fees, beneficiary intention and split. Any disagreement is a
finding. Reconcile the **income basis** (gross incl. vs excl. super) since it
drives the IP 70% figure. Address anything the KYC flagged to confirm before
implementation (member numbers, unallocated balances, health disclosures).

## Wrong-client / template contamination
Sweep the whole document for residue from another file: a fund that isn't the
client's, a family structure that doesn't match, a wrong occupation/employer, or
prior-matter names. Treat any as Critical, and scrutinise the surrounding section
line by line once you find one.

## Internal cross-section consistency
The same fact appears in many places (exec summary, recommendation summary,
detailed recommendations, needs analysis, cover tables, "in your best interest"
bullets, projections). They must agree — including recommendation **numbering**
(known-template-defects #2), sums insured, benefit amounts, fees, balances, ages,
dates. Note even $1 / $1,000 mismatches as Minor; a reviewer still bounces them.

## Misleading or overstated statements
- Claims that contradict the product ("2-year benefit period provides long-term
  protection"; "reducing costs" when total cost rises; "we increased your Life
  cover" when it was reduced).
- "Best available" not supported by the comparison shown.
- Past performance must carry the standard disclaimer and not be framed as a
  forecast or guarantee; watch loose "guarantee" wording.
