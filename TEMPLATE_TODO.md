# Template authoring TODO

Tracked separately from the SOA-agent engineering work (2026-09-01) because each item
below means writing new, compliance-sensitive advice text and inserting new
`{{DeleteIf...}}`/`{{End...}}` conditional marker pairs into the live
`newsoatool/Master_SOA_Template.docx` — content decisions for the paraplanner/adviser
team, not something to invent unsupervised in code.

**Until each item below is converted into a real conditional**, `newsoatool/soatool.py`
renders its `"⚑ ADVISER: ..."` instruction line as a visible orange adviser-flag
paragraph in the generated draft (via `strip_internal_instruction_notes()` /
`build_review_note_paragraph()`), rather than silently stripping it or leaving it as
client-facing body text. Search a draft for `"template gap — see TEMPLATE_TODO.md"` to
find every open item live in that specific draft.

## Found in `Master_SOA_Template.docx`

1. **Trauma — employed/unemployed.** Instruction: *"If the client is unemployed, retain
   the trauma paragraph above; otherwise remove it."* No `{{DeleteIf...}}` marker exists
   around either the instruction or the trauma paragraph above it — needs a conditional
   keyed on the client's employment status (`{{EmploymentStatus}}` is already extracted).

2. **Trauma — declined despite affordability.** Instruction: *"If the client can afford
   trauma cover but does not want it, add the agreed note here."* No marker. Needs a
   conditional (or a `{{TraumaDeclinedNote}}`-style data field) keyed on whatever records
   the client's decline decision — not currently captured anywhere in the entity model.

3. **Trauma — recommended.** Instruction: *"If trauma cover is being recommended, add the
   recommendation statement here."* No marker. Sits inside the already-working
   `{{DeleteIfNoScopedTrauma}}` block, so trauma-in-scope is already gated — this note is
   about a *narrower* choice (specific recommendation wording) within that block.

4. **Second linked-structure variant (Life+TPD+Trauma).** Instruction: *"If the assessed
   Life need is below the TPD (or Trauma) sum, retain the linked-structure statement
   below."* This is a SEPARATE paragraph from the already-wired `linked_structure_statement`
   rule (`DeleteIfTPDNotAboveLife`, in `soatool.CONDITIONAL_RULES`) — that one only covers
   TPD; this one covers TPD **and** Trauma linked together, and has no conditional of its
   own. Needs review to confirm whether it's a distinct decision (its own
   `{{DeleteIf...}}` key) or should be merged into the existing one.

5. **`{{DeleteIfNoUnderwrittenCover}}` (in `scenario_library.docx`, Scenario 2).** A bare
   marker with no matching `{{EndDeleteIfNoUnderwrittenCover}}` anywhere — an incomplete
   conditional block (found during the Workstream 4a code-registry test). Currently
   harmless (the stray tag is stripped as leftover plumbing; the sentence after it always
   shows), but never actually gates anything. Needs the closing tag added and the
   deciding logic confirmed (presumably: does the client currently hold underwritten
   cover with the insurer named in `{{CurrentInsurer}}`?).

## Resolved discrepancy — "premium frequency" and "rollover vs new policy"

The original 2026-09-01 brief named these as `{{DeleteIf...}}` conditionals; a text
search for that form found nothing. They do exist, just as a different placeholder
class — **bracket-style prose prompts**, not `⚑ ADVISER:` instructions or `{{code}}`
markers. `"rollover vs new policy"` was dropped from the conditional list entirely —
it's a narrative choice the amend-vs-replace scenario paragraph already handles, not a
missing conditional.

## Bracket-style placeholders (candidates for proper `{{code}}`s)

A second placeholder class, alongside `{{code}}`: `soatool.BRACKET_RESOLVERS` resolves
these where the deciding input is known, else renders `[FLAG: ...]` — same treatment as
an unresolved `{{code}}`, never left as a raw, unstyled bracket. Candidates below are
worth promoting to a real `{{code}}` (a stable name + a `data[...]` assignment) once
their resolver is proven correct across more than one client:

1. **Premium frequency** — `"[Monthly/ Quarterly/Six Monthly/Annually] upon renewal"`
   (5 occurrences in `scenario_library.docx`, Scenario 2). Resolver implemented: a
   rollover-funded policy → `"Annually"` (the premium is deducted alongside the
   rollover); no rollover-funded policy on record → `[FLAG: ...]`. Deciding input:
   `data["_policy_funding_methods"]`, set in `_run_generate()` from
   `read_existing_cover_summary()`'s per-policy funding field. Only handles the
   rollover case — a personal (non-super) funded policy's frequency isn't inferable
   from `premium_funding_method` alone (could be monthly or annually either way), so it
   correctly falls through to `[FLAG:]` rather than guessing.

2. **"[ADVISER — reason]"** (scope-out paragraph) and **"[adviser to insert the
   client's own words / reason for seeking advice]"** — named in the 2026-09-01 brief
   from a real client draft (Lange), but NOT found as static text in any of the three
   active templates by search. `{{ClientQuote}}` already gets exactly the second
   string as a generated fallback value in code (`_run_generate()`) when the field is
   otherwise empty — so it may be that this bracket text is code-generated output, not
   template source, and BRACKET_RESOLVERS' scan will pick it up wherever it appears.
   No resolver added yet — the deciding input (what "reason" text to insert, and for
   which scope-out) isn't confirmed. Needs the paraplanner to confirm the exact
   template location (or draft) before a resolver can be written.

## Process, once wording is supplied

## Process, once wording is supplied

For each item: agree the exact conditional key name and deciding boolean, add the
`{{DeleteIf<Key>}}`/`{{End...}}` pair around the relevant paragraph(s) in the .docx
(Word, not code), add the entry to `soatool.CONDITIONAL_PAIRS`, and add a
`soatool.CONDITIONAL_RULES` entry (`id`, `deciding_input`, `keep`, `delete`,
`condition_key`, `instruction_text` — the last one lets `strip_internal_instruction_notes`
silently retire the now-redundant `"⚑ ADVISER:"` note instead of flagging it forever).
Re-run `tests/test_template_code_registry.py` and regenerate the Whitfield draft to
confirm the flag disappears and the correct branch survives.
