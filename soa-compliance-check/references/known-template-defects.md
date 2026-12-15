# Known template defects — check these EVERY time

These recur across nearly every Brightday SoA because they live in the shared
templates and the needs-analysis calculator, not in one paraplanner's work.
Check all of them on every document, regardless of client. Fixing them at the
template level would remove most of them at source — worth raising separately.

## 1. Allocation variance vs the ±12% tolerance
The asset-class tolerance is **±12%** (raised from ±10% — the template and this
check now use ±12%). The Pearl X High Conviction model target is **98% growth /
2% defensive**, and recommended holdings routinely come out around **~87% growth
/ ~13% defensive** — a growth variance of about **−10.85%** and defensive
**+10.22%**. Under the **±12%** tolerance that variance is **within tolerance**,
so a "within expectations" note is truthful and this is **not** a finding. Only
flag when a subtotal variance **exceeds ±12%** while the note still claims "within
expectations" — that contradiction is the defect. Note: the "High Growth / High
Conviction" *label* is correct (High Conviction IS a High Growth profile) — do
not raise the naming; this check is only about a variance that genuinely exceeds
±12% under a false tolerance note.

## 2. Recommendation numbering: summary vs detail don't match
The summary "Our Recommended Strategies" list and the detailed "Our strategy
recommendations" section disagree on what Recommendation 4 (and 5) is. Typically
the **summary** lists Rec 4 = "maintain $10,000 so your insurance doesn't lapse,"
while the **detail** lists Rec 4 = "apply for underwritten insurance" — with the
maintain-$10k action folded into detailed Rec 1 and "apply for insurance" absent
from the summary. Also the summary Rec 1 often says "move your existing funds"
(implying a full rollover) while the detail correctly describes a **partial**
rollover leaving $10,000. Reconcile into one complete, consistently numbered set.

## 3. Unresolved placeholders
- **`[Any/Own]` or `[Any]`** in the TPD "Occupation definition" line — the
  drafter never chose Any vs Own occupation. Material term left as a placeholder.
- **"once you have selected [your daughters / a recipient] as your beneficiary"**
  in the detailed estate recommendation — reads as if no beneficiary has been
  chosen, even when the summary already names them.
- **`{{ClientQuote}}`**, **`your -`**, and other merge fields.

## 4. Life "selected through our needs analysis calculator" — misattribution
Where TPD is linked to Life, Life is uplifted to sit at (or above) the TPD sum.
The strategy page then says "The Life insurance cover of $X was selected through
our insurance needs analysis calculator." This is usually **false** — the
calculator produced a *different* life figure; $X is the linked-TPD number. State
the honest rationale: the assessed life need was $A, and because TPD ($B) is a
linked extension of Life, Life is set to $B to accommodate the structure.

## 5. "As your recommended TPD cover exceeds your current Life cover…"
This linked-structure note is often wrong or ambiguous. "Current Life cover" is
read as the *existing* policy when it should mean the *assessed life need*. In at
least one case the note claimed Life was **increased** to accommodate TPD when
Life was in fact **reduced** (e.g. $500k default down to a $117k linked figure).
Check the note against what actually happened; rewrite to name the assessed need.

## 6. "Child-raising costs" inflating the needs analysis for childless clients
The Life DIME "Expenses" row is templated as "Child-raising costs + funeral +
debts." Flag it **only when a child-raising amount actually feeds the client's own
needs-analysis figures** — i.e. a **non-zero** child-raising / expenses input for a
client with **no dependent children**, where it inflates the assessed Life cover.

**Do not flag** the phrase where it merely appears in the generic **methodology /
background appendix** (the "how DIME works" explanation, formula rows, or the
Appendix "Background to Insurance" section) — that is standard reference text that
applies to every SoA and carries no client figure. Flagging it there is noise.
Quick test before raising it: is there a **dollar amount** attached to child-raising
in *this client's* calculation, and is it **> $0** despite no dependent children? If
not, skip it.

## 7. Leftover trauma / IP fragments after scoping them out
When Trauma or IP is scoped out, template residue survives:
- Headings like "Apply for Death, TPD, Income Protection **& Insurance Cover**"
  or "…**& Trauma** Insurance Cover" (stray "&" or "Trauma" left behind).
- Body lines listing "Life, TPD, **and income protection** premiums funded via
  rollover" when IP is out of scope.
- In one case the *entire* insurance strategy was built around replacing
  "Trauma" cover the client neither held nor wanted.
- A **wrong reason** for the exclusion (e.g. "excluded due to cost preference"
  when the KYC says trauma was simply *not discussed*).

## 8. Scope-out clauses that assert declines not in the file note
Advice Limitations routinely state the client "indicated you do not wish to
receive advice" on debt/cash-flow and personal investments, when the KYC only
records declines of insurance/contributions. Attributing declines the client
never made is a file-integrity problem — revert to neutral scope wording or
confirm.

## 9. Needs-analysis trailing fragment
The needs-analysis intro often ends mid-sentence: "Depending on your
circumstances and preferences." Tidy it.

## 10. IP monthly benefit off by ~$1 or ~$1,000
The strategy page and the needs analysis sometimes state slightly different IP
monthly benefits ($4,246 vs $4,247), or the strategy uses the raw 70% figure
while the needs analysis nets something off. Reconcile to one figure that matches
the client's instruction.

## 11. "passed to them" when only one beneficiary is nominated
Estate Rec often reads "…passed to **them**" when a single beneficiary (e.g. the
spouse) is named. Grammar/agreement.

## 12. Data-entry corruption in assets/liabilities and contact details
Watch for a **liability listed as an asset** (e.g. "Car Loan $19,000" under
Assets), the same item appearing in both sections at different amounts, a
**duplicated address**, or **test/placeholder contact details** (e.g. an obviously
fake email). Reconcile against the KYC.
