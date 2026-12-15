# Logging hardening standard

The audit dashboard is only as complete as the per-client logs feeding it. Today
the seven client-facing skills log in three different ways, and most only log a
**clean completion** — a run that crashes or is refused often writes nothing, so
the audit trail silently misses exactly the runs that most need auditing.

This standard closes those holes. Apply it to each skill in the live repo on a
`feature/audit-logging-hardening` branch and PR per the normal flow. It changes
only the "Log the run" step of each SKILL.md (and, for the pipeline end, adds one
call). It does **not** change `changelog.py` — that library is already correct.

## Principle: every run logs, including failures

The log-append step must run **whether the skill succeeded or not**. The status
field already supports it (`completed | failed | stopped | partial`). The fix is
to build the entry and append it from a place that always executes — a shell
`trap`, a `finally`, or an explicit failure path — not only after the happy path.

Minimum contract per skill:
- **completed** — as today.
- **failed** — the skill hit an error / hard-refused (e.g. preflight exit 2). Log
  a `failed` entry naming the reason in `notes`, before surfacing the error.
- **partial** — produced some but not all outputs (e.g. some cells left as
  `[FLAG]`). Log `partial` with the shortfall in `flags`/`notes`.
- **stopped** — the user aborted mid-run. Log `stopped` if reachable.

An unlogged failed run is the one thing the self-audit cannot see. Never let a
changelog write failure block the skill — but never skip it on the error path
either.

## Principle: one invocation style

Converge the three current styles onto one. Each skill ships its own
`scripts/changelog.py`; call it by an absolute, skill-anchored path so the working
directory never matters:

```bash
# Canonical "Log the run" step. Build the entry JSON first, then append.
# STATUS is set to completed|failed|partial|stopped by the skill's own logic;
# default it to "failed" so an early crash still logs the truth.
STATUS="${STATUS:-failed}"
python3 "$SKILL_DIR/scripts/changelog.py" append \
  --client-folder "$CLIENT_FOLDER" \
  --entry "$ENTRY_JSON"
```

where `$SKILL_DIR` is the skill's own directory
(`~/.openclaw/workspace/skills/<skill>`), `$CLIENT_FOLDER` the resolved client
root, and `$ENTRY_JSON` the temp file the skill already writes. Skills that keep
`changelog.py` in their root rather than `scripts/` (soatool, newsoatool) call
`"$SKILL_DIR/changelog.py"` — adjust the one path segment, keep everything else.

## Principle: log-then-refresh at pipeline end

After the final skill in a pipeline logs its run, refresh the book-wide dashboard
— read-only and non-blocking:

```bash
# End-of-pipeline audit refresh. NEVER blocks: on any error, warn and continue.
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

Attach this once, at the true pipeline end — after `soa-compliance-check` step 6.5
and/or `finalise.py`. Do not attach it to every skill; the per-skill logs are the
source of truth, and the dashboard is a rollup that only needs refreshing when the
book changes.

## Scope note

`pearl-performance-tables` stays unlogged by design (no client folder). That is a
correct exception, not a gap — the aggregator does not expect an entry from it.
Leave it alone.
