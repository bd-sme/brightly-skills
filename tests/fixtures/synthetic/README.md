# Synthetic "Whitfield" regression case

A fictional client (Marcus Whitfield, WA) whose Fact Finder, KYC file note, insurance
needs calculator, existing-cover summary, OMNILife quote, fee comparison workbook, and
generated SOA draft + OFA are ALL derived from one file, [`case.py`](case.py) — so every
figure reconciles across documents by construction, except a set of deliberate,
documented gaps (`case.DELIBERATE_GAPS`) that are the actual regression targets for the
SOA-agent workstreams (preflight-extraction, entity-model, template-fill).

Never contains real client data — checked automatically by
[`tests/scripts/check_denylist.py`](../../scripts/check_denylist.py), installed as a
pre-commit hook (see [`tests/scripts/install_hooks.sh`](../../scripts/install_hooks.sh)).

## Regenerating

```bash
python3 tests/fixtures/synthetic/generate_synthetic_case.py
```

Rebuilds every file from `case.py` in one pass (see "Build order" below), then runs the
denylist check over everything it wrote. Do this after any change to `case.py` or to any
of the `build_*.py` scripts, and before running the acceptance test suite.

## Build order

Each step is its own `build_*.py` script — run standalone (`python3 build_fact_finder.py
[dest]`) or all together via `generate_synthetic_case.py`, which also wires later steps'
inputs from earlier steps' outputs (e.g. the needs calculator reads the Fact Finder that
was just built, not a separately-hand-maintained copy):

1. **`build_fact_finder.py`** → `Fact_Finder_Whitfield.xlsx`. Populates all three sheet
   conventions the three real Fact Finder readers use (kycnote's "Type Here" label
   lookup, soatool's numeric row/col, inscalc's "Insurance Inputs" sheet) — a real Fact
   Finder uses only one convention at a time; this fixture writes all of them so it
   exercises every reader.
2. **`build_kyc_note.py`** → `Marcus Whitfield KYC File Note.docx`, via kycnote's real
   `build_kyc.py` from a content JSON derived from `case.py`.
3. **`build_needs_calculator.py`** → `Insurance Needs Calculator - Marcus Whitfield.xlsx`
   + `Brightly/Marcus Whitfield_ff_inputs.json`, by chaining inscalc's real
   `extract_ff_inputs.py` (run with `--client-folder`, landing the inputs snapshot into
   `Brightly/` independent of whether recalculation succeeds) → a hand-built blank
   calculator template → `populate_inscalc.py`. **Deliberately never recalculated**
   (no LibreOffice pass) — this is the "stale workbook" gap (see below), and it's what
   the F-08 hard-stop in `extract_results.py` exists to catch.
4. **`build_insurance_summary.py`** → `TAL Existing Cover Summary - Marcus Whitfield.docx`
   — a plain reference document for Marcus's two EXISTING TAL policies (read by
   `read_existing_cover_summary()`), not an OMNILife quote (that's a NEW policy — see
   step 6).
5. **`build_fee_workbook.py`** → `Fee Comparison - Marcus Whitfield.xlsx` +
   `_fee_scenario.json`, via client-fee-comparison's real `build_workbook.py`. The
   scenario JSON is reused directly as `_run_generate()`'s `fee_scenario` config in step
   7, so the in-SOA fee table and the standalone fee-comparison workbook agree.
6. **`build_omnilife_quote.py`** → `Insurance Summary - Marcus Whitfield.docx` — a
   synthetic OMNILife quote comparison (one insurer, TAL) in the exact table structure
   `read_omnilife_quote()` parses (client details / comparison summary / one 9-table
   insurer block). This is what resolves `{{RecommendedInsurer}}`, `{{r1}}`–`{{r4}}`,
   `{{p1}}`, `{{p2}}`, `{{f1}}`, `{{waitingperiod}}`, `{{benefitperiod}}` — added
   2026-09-01 specifically so these codes have real data to resolve from instead of
   flagging every time.
7. **`build_soa_and_ofa.py`** → `Brightly/SOA_Draft_Marcus_Whitfield_<date>.docx` +
   `Brightly/OFA_Draft_Marcus_Whitfield_<date>.docx`, by calling
   `newsoatool.soatool._run_generate()` directly — the SAME function
   `python3 soatool.py --config ...` calls, with `client_folder` set to the fixture
   directory so it auto-discovers everything steps 1–6 just built. **Not** a hand-rolled
   partial reimplementation — using the real, full pipeline is what makes the `{{`/
   bracket/`[FLAG:` counts (see below) a genuine measure of the fill engine's coverage.

## Deliberate gaps (`case.DELIBERATE_GAPS`)

Documented in `case.py` itself, alongside the field each one comes from. Summary:

| Gap | What it reproduces |
|---|---|
| `missing_investment_loan` | An investment property's $410,000 loan (FF row 77) — inscalc didn't read this row at all before 2026-09-01 |
| `dependant_count_mismatch` | FF's own dependant list (1 child) vs the needs calculator's `children_ages` (2) |
| `liquid_savings_conflict` | Three different liquid-savings figures on record (FF cell, KYC-stated, SME override) — none silently preferred |
| `stale_workbook` | Needs calculator never recalculated — child ages entered but cached formula cells read 0/blank |
| `composite_income_text` | Gross income entered as free text ("$185,000 base + $65,000 annual bonus"), not a bare number |
| `dual_policy_over_insurance` | Two stacked Life/TPD policies from the same insurer, well above the client's stated need |
| `fund_insurer_similarity_trap` | The super fund ("Mercer Super Trust") and the standalone insurer ("TAL") must never be concatenated into one field |

## The `{{` / bracket / `[FLAG:` pre-commit check

Per `newsoatool/SKILL.md`'s "Required pre-commit check": regenerate this fixture and
grep the generated SOA draft (`Brightly/SOA_Draft_*.docx`) for three counts, recorded in
the commit message for any change to the fill engine:

- **`{{`** — a raw, unresolved template code. Target: **0**, always. Any non-zero count
  is a bug, not a "known gap" — see `newsoatool.UNMAPPED_CODES` (deliberately kept
  empty; `tests/test_template_code_registry.py` asserts this).
- **brackets** (`\[[^\]]{4,}\]` not starting with `[FLAG:`) — a bracket-style prose
  placeholder (e.g. `"[Monthly/ Quarterly/...]"`) that wasn't resolved OR converted to a
  `[FLAG:]` marker. Target: **0**, always — see `newsoatool.BRACKET_RESOLVERS` and
  `TEMPLATE_TODO.md`.
- **`[FLAG:`** — a code or placeholder with genuinely no resolver this run. Target:
  **under 10** for Whitfield specifically (not a universal zero — some of Whitfield's
  gaps are deliberate, e.g. `NeedsAnalysisTable` because the needs calculator is
  deliberately stale). List and justify each one in the commit message; a count going
  UP without an explanation in the same commit is a regression signal.

Run `tests/test_workstream4b_computed_tables.py` (its `test_pre_commit_counts`) to check
and print these automatically.

## Not built (yet)

**A fixtures README this stable** was itself deferred until the shape settled — this
file is that README, added once the SOA/OFA generation (step 7) landed and the
pre-commit count targets were achievable. If you're extending this fixture, prefer
adding a new `build_*.py` step over hand-editing an existing one's output — the whole
point is that every file traces back to `case.py` through real production code.
