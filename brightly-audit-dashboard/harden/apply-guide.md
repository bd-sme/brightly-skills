# Apply guide — per-skill logging hardening

> **The concrete, apply-ready old→new edits are in [`patches.md`](patches.md)** —
> generated from each skill's actual current text. This file is the overview /
> rationale; `patches.md` is what you paste into the live repo.

Change list for the six in-scope client-facing skills, keyed to the current
"Log the run" step in each SKILL.md (line numbers as of the recon; confirm before
editing). Two changes per skill: (1) converge on the canonical invocation path,
(2) ensure the entry is appended on the failure path too, with the right `status`.
See `logging-standard.md` for the canonical snippet.

`super-insurance-tracker` is **excluded** — it is a personal skill, out of scope.

Do these in the **live repo** on `feature/audit-logging-hardening`, not in the
Do-Not-Touch backup. One PR; human review before merge to master.

> **STATUS (2026-09-18): APPLIED.** All six SKILL.md failure-path/logging-contract
> edits below and the `changelog.py` placeholder guard are already in `master`.
> The last remaining gap — three `changelog.py` copies (`soatool`, `newsoatool`,
> `super-insurance-tracker`) had drifted and were missing the 2026-09-09
> `_verify_outputs` output-staleness check — was reconciled on this branch, so all
> seven copies are once again byte-identical. Audit-dashboard `smoke_test.py`: 18/18.
> This guide is retained as the rationale record.

| # | Skill | SKILL.md step | Current call | Change |
|---|-------|---------------|--------------|--------|
| 1 | `kycnote` | Step 6 area (`SKILL.md:591`) | `python3 ~/.openclaw/workspace/skills/kycnote/scripts/changelog.py append …` | Path is already canonical. Add a failure-path append (`status:"failed"`, reason in `notes`) so an aborted KYC still logs. |
| 2 | `inscalc` | Step 6.5 "Log the run" (`SKILL.md:775-784`) | `python3 ~/.openclaw/workspace/skills/inscalc/scripts/changelog.py append …` | Path canonical. **Highest value:** log a `failed` entry when the LibreOffice recalculation / calculator step errors — today that path can exit without logging. |
| 3 | `soatool` | Step 5.6 "Log the run" (`SKILL.md:500-513`) | `python3 changelog.py append …` (bare; relies on workdir) | Replace with `python3 "$SKILL_DIR/changelog.py" append …` (note: root, not `scripts/`). Add `partial` logging when the draft still contains `[FLAG]` markers. |
| 4 | `newsoatool` | Step 5.6 "Log the run" (`SKILL.md:630-643`) | `python3 changelog.py append …` (bare; relies on workdir) | Same as soatool. Also: **preflight hard-refuse (exit 2)** should log a `failed` entry with the `refuse_reason` before exiting — that is a run that happened and must be auditable. |
| 5 | `client-fee-comparison` | Step 5.5 "Log the run" (`SKILL.md:194-204`) | `python3 scripts/changelog.py append --client-folder "[ClientFolder]" …` | Fix the literal `[ClientFolder]` placeholder to the resolved path variable (today it can log against a non-path). Converge to `"$SKILL_DIR/scripts/changelog.py"`. |
| 6 | `soa-compliance-check` | Step 6.5 (`SKILL.md:334-345`) | `python3 scripts/changelog.py append …` (also reads: `summary`, `read --unresolved-only`) | Path canonical. It already both reads and writes the log — the model to copy. **Attach the end-of-pipeline audit refresh here** (after 6.5 / before or after `finalise.py`), per `logging-standard.md`. |

## Not in scope

- `super-insurance-tracker` — personal skill; excluded by request.
- `pearl-performance-tables` — no client folder, no log. Correct exception; do not
  add logging.
- `changelog.py` — already handles atomic append, locking, corrupt-file
  quarantine, and the full status/severity/resolution vocabulary. One guard added
  in this PR: `append_entry` now refuses an unsubstituted placeholder
  (`[ClientFolder]`, `<client_folder_root>`) or a non-existent client folder,
  instead of silently creating a junk `[ClientFolder]/Brightly/changelog.json`.
  The 7 copies stay byte-identical.

## Verify after applying

Run the aggregator against a synthetic fixture (see the skill's smoke test) and
confirm:
- a forced `failed` run appears both as a `run` and as a `run-failed` gap;
- a draft left with `[FLAG]` logs `partial`;
- `client-fee-comparison` logs against a real path, not `[ClientFolder]`;
- the end-of-pipeline refresh updates `Brightly Audit Trail.html` and never blocks
  finalise when the Admin folder is offline (it should fall back to `docs/`).
