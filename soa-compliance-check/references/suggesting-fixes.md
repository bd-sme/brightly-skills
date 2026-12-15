# Suggesting fixes

This skill now does two things for every finding: (1) identify the issue, and
(2) **suggest a fix**. Suggestions are for a human to review and apply — Brightly
proposes, the paraplanner/adviser decides and edits. Brightly never edits the
live document, never approves advice, and never applies a fix silently.

## Non-negotiable rules

1. **Suggest, don't impose.** Output goes into the findings report as a proposed
   fix. A person applies it (ideally as a tracked change). Say so.
2. **Never invent client facts.** If the correct value depends on information not
   in the KYC / spreadsheet / SoA (a beneficiary split, an occupation, a
   confirmed nomination status, a member number, a re-quote), the fix is
   "obtain/confirm X from the client or adviser" — not a made-up number. A
   fabricated value is worse than a flagged gap.
2a. **Standard template wording is not rewritten (2026-11-12).** Don't propose rewording,
   personalising or "improving" approved template/library sentences, e.g. "The time between
   your current age (…) and retirement (…) is reasonably significant." or the "Other Insurance
   Strategies Considered" paragraph. Only filled-in values may be wrong; fix those. If the
   standard sentence itself doesn't fit the client, the fix is [adviser decision], not new wording.
   **Recommended insurer isn't the cheapest** (the paragraph says it "is cheaper"): the fix is
   [adviser decision], either recommend the cheapest (Brightday default) or state the adviser's
   actual reason. Never justify the choice by feature score.
3. **A suggested fix must itself be compliant.** Don't propose wording that
   overstates, don't propose nominating a non-eligible beneficiary, don't propose
   a sum you can't support. If in doubt, downgrade to an option or a "confirm."
4. **Don't dictate professional judgment.** For best-interests calls
   (sum insured, an override, whether to replace cover, affordability), present
   options and the trade-offs and state what the adviser must decide/justify —
   don't assert one answer as "the fix."
5. **Ground fixes in house standards.** Use the wording in `fix-library.md` for
   the recurring template defects so corrections are consistent across the book.
   Keep the adviser's voice and keep client-facing text plain.
6. **One source of truth per fact.** When a figure differs across sections,
   identify which source governs (usually the KYC instruction or the needs
   analysis), state it, and align the others to it.

## Fix taxonomy — match the fix to the issue type

Label every suggested fix with one of these so the reader knows how much scrutiny
it needs:

- **[safe to apply]** — deterministic and self-contained: unresolved placeholder,
  typo, grammar, stray heading fragment, arithmetic, fee-cap application, a
  duplicated line. Propose the exact corrected text/number.
  *e.g.* `[Any/Own]` → choose per the recommendation ("Any Occupation"); stray
  "& Insurance Cover" → "Insurance Cover".

- **[confirm value]** — you know what's inconsistent and which source should
  govern, but the number should be confirmed before it's locked in: a sum insured
  that must match the KYC target, a cross-section figure to reconcile, an IP
  benefit to align to the needs analysis. Propose the value AND name its source.
  *e.g.* "Set Life to $800,000 to match the client's instruction (KYC) — or, if
  departing upward, justify why; the current $1,196,704 matches neither the
  request nor the DIME figure."

- **[reword]** — inaccurate or misleading prose. Propose replacement text,
  usually straight from `fix-library.md`.
  *e.g.* the "selected through our needs analysis calculator" life line → the
  honest linked-structure wording.

- **[adviser decision]** — a genuine best-interests / suitability judgment.
  Present 2–3 options with trade-offs and the test the adviser must meet. Do not
  pick for them.
  *e.g.* over-insured life for a single client: Option A reduce to the Capital
  Needs figure (~$X, tailored to no dependants); Option B retain higher cover if
  the client has a specific reason — document it. State that income-replacement
  life needs a dependant to justify it.

- **[confirm with client/adviser]** — the fix needs input the file doesn't hold.
  State exactly what's needed and from whom.
  *e.g.* "Confirm the 80/20 split is Samuel 80% / Samantha 20% and that Samantha
  meets the de facto cohabitation test before this can be a binding nomination;
  if she doesn't, it can't be nominated directly."

## How to present a suggested fix

For each finding, after the "what's wrong" line, add a **Fix** line:

> **Page 17 — Life rationale.** "The Life insurance cover of $790,000 was selected
> through our insurance needs analysis calculator." The calculator produced
> $658,878; $790,000 is the linked-TPD figure.
> **Fix [reword]:** replace with — *"Your assessed Life need is $658,878. Because
> your TPD cover ($790,000) is structured as an extension of your Life cover, your
> Life cover cannot be less than your TPD cover, so we have recommended Life cover
> of $790,000 to accommodate this structure."*

Then, at the end of the report, add a **Suggested edits (for review)** block: a
compact, ordered list of every proposed change as `Page N — locate: "<short
quote>" → replace with: "<text>"` (or "→ recompute" / "→ confirm with client").
This is the paraplanner's worklist and the basis for a later tracked-changes
pass. Keep [adviser decision] and [confirm] items in a separate short list so
they aren't mistaken for mechanical edits.

## Scope note (suggest, don't apply to the original)

These suggestions are written into the **"Draft Checked" outputs** in the
client's Brightly folder (see SKILL.md step 6): a marked-up *copy* of the draft
(`scripts/annotate_soa.py` highlights each flagged paragraph and inserts a
"⚑ Brightly QA" note with the fix) plus the findings report. The **original SoA
Draft is never modified**, and the skill **never writes a FINAL SoA** — the
paraplanner/adviser reviews the annotations, applies the edits, and saves the
FINAL themselves. All fix types are annotated for visibility, but [confirm
value], [adviser decision] and [confirm with client] items remain decisions for
a human — the marked-up copy flags them, it does not resolve them.
