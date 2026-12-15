# brightly-audit-dashboard

Book-wide audit trail for Brightly skill runs. Aggregates every client's
`[ClientFolder]/Brightly/changelog.json` into one self-audited dashboard: who ran
what skill on which client, every flag raised, how it was resolved and by whom,
plus a self-audit of the logging itself (missing/corrupt logs, failed runs, stale
flags, SOAs generated but never QA'd, issues recurring across clients).

Read-only over client folders. Writes only `docs/audit-state.json` and the
dashboard HTML in the Admin `Caillin` folder (with a `docs/` fallback).

## Layout

```
SKILL.md                        the skill definition (trigger, paths, run steps)
audit-dashboard-template.html   single-file dashboard template (data injected at render)
scripts/aggregate.py            walk client folders -> audit-state.json (+ self-audit)
scripts/render.py               inject state into the template -> dashboard HTML
tests/smoke_test.py             synthetic fixture; asserts findings + every gap type
harden/logging-standard.md      standard for making every skill log every run
harden/apply-guide.md           per-skill change list to apply that standard
```

## Run

```bash
python3 scripts/aggregate.py --onedrive-root "$HOME/Library/CloudStorage/OneDrive-brightday" --out docs/audit-state.json
python3 scripts/render.py --state docs/audit-state.json --template audit-dashboard-template.html \
  --out "…/Admin ( Do Not Touch )/Caillin/Brightly Audit Trail.html" --fallback docs
python3 tests/smoke_test.py      # no real data; builds a temp fixture
```

## Deploy

This folder is the skill source — commit it to the `brightly-skills` repo on a
`feature/audit-dashboard` branch and PR to `release-develop` per the repo's flow.
The dashboard HTML output is the only thing that belongs in the Admin folder; the
skill source belongs in the repo. See `SKILL.md` for the client-root path
discrepancy that must be confirmed on the live host before first real run.
```
