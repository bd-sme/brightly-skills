# Logging hardening — applied patches

Concrete old→new edits generated from each skill's **actual current text** in the
live repo (verified against the on-disk copy 2026-09-02). Apply each on
`feature/audit-logging-hardening`, one PR, human review before master. Each patch
does two things per the standard: (1) converge the invocation on an absolute,
workdir-independent path, (2) make the run log **even when the skill fails**, with
the right `status`.

`super-insurance-tracker` (personal) and `pearl-performance-tables` (no client
folder) are intentionally excluded.

---

## 1. kycnote — `kycnote/SKILL.md`, Step 5 "append it" (~line 588–597)

Path is already canonical; add the failure-path contract.

**OLD**
````markdown
Then append it:

```bash
python3 ~/.openclaw/workspace/skills/kycnote/scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/kycnote_temp/[client]_changelog_entry.json"
```

This runs silently (no need to mention it to the user) unless it errors — a changelog
write failure should never block the KYC note being reported as done.
````

**NEW**
````markdown
Then append it:

```bash
python3 ~/.openclaw/workspace/skills/kycnote/scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/kycnote_temp/[client]_changelog_entry.json"
```

**Log the run even if this skill failed.** Build and append the entry from a point
that always executes, setting `status`: `completed` on success, `failed` if the KYC
note could not be produced (name the reason in `notes`), `stopped` if the user
aborted. An unlogged failed run is the one thing the audit dashboard cannot see.
This runs silently (no need to mention it to the user) unless it errors — a
changelog write failure should never block the KYC note being reported as done.
````

---

## 2. inscalc — `inscalc/SKILL.md`, Step 6.5 (~line 781–796)

Path already canonical. Make the LibreOffice-recalc failure log a `failed` run,
not just a flag on a run that may never get logged.

**OLD**
````markdown
```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/inscalc_temp/[client]_changelog_entry.json"
```

Flag anything the adviser should be aware of — most runs have zero or one flag:
````

**NEW**
````markdown
```bash
python3 ~/.openclaw/workspace/skills/inscalc/scripts/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/inscalc_temp/[client]_changelog_entry.json"
```

**Log the run even if the calculator step failed.** If the LibreOffice
recalculation errors or the run stops before results are produced, still append an
entry with `status: "failed"` and the reason in `notes` — do not exit without
logging. On success use `status: "completed"`. A failed inscalc that never logs is
invisible to both `soa-compliance-check` and the audit dashboard.

Flag anything the adviser should be aware of — most runs have zero or one flag:
````

---

## 3. soatool — `soatool/SKILL.md`, Step 5.6 (~line 507–513)

Converge the bare call onto an absolute path; add `partial`/`failed` logging.

**OLD**
````markdown
```bash
python3 changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

(Run with `workdir` set to this skill's directory, same as the other scripts.)
````

**NEW**
````markdown
```bash
python3 ~/.openclaw/workspace/skills/soatool/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

**Log the run even if generation failed or was incomplete.** Set `status`:
`completed` on a clean draft; `partial` if the draft still contains any `[FLAG]`
markers (note the shortfall in `flags`/`notes`); `failed` if the SOA could not be
produced. Append from a point that always runs, so a crash still records the truth.
(Absolute path above — no longer depends on `workdir`.)
````

---

## 4. newsoatool — `newsoatool/SKILL.md`, Step 5.6 (~line 637–643)

Same as soatool, plus log the preflight hard-refuse.

**OLD**
````markdown
```bash
python3 changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

(Run with `workdir` set to this skill's directory, same as the other scripts.)
````

**NEW**
````markdown
```bash
python3 ~/.openclaw/workspace/skills/newsoatool/changelog.py append \
  --client-folder "<client_folder_root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

**Log the run even if generation failed or was incomplete.** Set `status`:
`completed` on a clean draft; `partial` if any `[FLAG]` markers remain; `failed`
if it could not be produced. **Also log the preflight hard-refuse:** when
`--preflight` exits with code 2 (e.g. insurance in scope but no inscalc results),
append a `failed` entry naming the `refuse_reason` in `notes` before surfacing the
refusal — a refused run still happened and must be auditable. (Absolute path
above — no longer depends on `workdir`.)
````

---

## 5. client-fee-comparison — `client-fee-comparison/SKILL.md`, Step 5.5 (~line 200–210)

Fix the literal `[ClientFolder]` (today it can log against a non-path), converge
the path, add failure logging.

**OLD**
````markdown
```bash
python3 scripts/changelog.py append \
  --client-folder "[ClientFolder]" \
  --entry "/tmp/[client]_changelog_entry.json"
```

Include a flag when the current fund was unbanked (from Step 4b) — `severity:
"material"`, `field: "features_bank"`, `issue`: the same fund-name text as the
document's flag, `resolution: "unresolved"`. If the current fund WAS banked (no flag
in the document), `flags` is `[]`. This runs silently unless it errors — a changelog
write failure should never block the comparison being reported as done.
````

**NEW**
````markdown
```bash
python3 ~/.openclaw/workspace/skills/client-fee-comparison/scripts/changelog.py append \
  --client-folder "<resolved client folder root>" \
  --entry "/tmp/[client]_changelog_entry.json"
```

Pass the **resolved** client folder path to `--client-folder` — never the literal
`[ClientFolder]` placeholder, or the entry logs against a folder that does not
exist. **Log the run even if the comparison failed:** on failure append a
`status: "failed"` entry with the reason in `notes`. Include a flag when the
current fund was unbanked (from Step 4b) — `severity: "material"`, `field:
"features_bank"`, `issue`: the same fund-name text as the document's flag,
`resolution: "unresolved"`. If the current fund WAS banked (no flag in the
document), `flags` is `[]`. This runs silently unless it errors — a changelog write
failure should never block the comparison being reported as done.
````

---

## 6. soa-compliance-check — `soa-compliance-check/SKILL.md`, after §6.5 (~line 345)

Path already canonical and it already reads+writes the log (the model). Attach the
**end-of-pipeline audit-dashboard refresh** here — read-only, non-blocking. Insert
immediately after the existing append block (after line ~345), before "Map every
finding…".

**INSERT (new paragraph + block)**
````markdown
After the findings are logged, refresh the book-wide audit dashboard. This is
read-only over the client folders and **must never block** — on any error, warn and
continue; it is not part of the QA result:

```bash
AUDIT_DIR=~/.openclaw/workspace/skills/brightly-audit-dashboard
python3 "$AUDIT_DIR/scripts/aggregate.py" \
  --onedrive-root "$HOME/Library/CloudStorage/OneDrive-brightday" \
  --out "$AUDIT_DIR/docs/audit-state.json" \
&& python3 "$AUDIT_DIR/scripts/render.py" \
  --state "$AUDIT_DIR/docs/audit-state.json" \
  --template "$AUDIT_DIR/audit-dashboard-template.html" \
  --out "/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Documents/Admin ( Do Not Touch )/Caillin/Brightly Audit Trail.html" \
  --fallback "$AUDIT_DIR/docs" \
|| echo "audit dashboard refresh skipped (non-fatal): $?"
```

(If `finalise.py` runs later in step 8, the refresh may instead be attached there,
so the dashboard reflects the finalised file. Attach it in ONE place only.)
````

---

## Verify after applying

Run `python3 tests/smoke_test.py` in the audit-dashboard skill (synthetic fixture,
no real data) and confirm on a real dry-run:
- a forced `failed` run appears as a `run` and a `run-failed` gap;
- a draft left with `[FLAG]` logs `partial`;
- `client-fee-comparison` logs against a real path, not `[ClientFolder]`;
- `newsoatool --preflight` exit-2 logs a `failed` entry with the refuse reason;
- the end-of-pipeline refresh updates `Brightly Audit Trail.html` and, with the
  Admin folder offline, falls back to `docs/` without blocking finalise.
