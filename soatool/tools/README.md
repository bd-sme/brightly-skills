# Build tools (dev-side) — regenerate the bundled artifacts

These scripts **produce** the runtime artifacts that ship inside the skill. They are NOT
used at runtime and are NOT deployed to Brightly — run them on a dev machine that has the
finalised templates + factsheets synced, then commit the regenerated outputs.

Paths inside these scripts point at the dev-box source locations (finalised templates,
Pearl factsheets, the sandbox). Update those constants for your machine before running.

| Script | Produces (bundled in the skill) | Source it reads |
|---|---|---|
| `build_master.py` | `Master_SOA_Template.docx` | the Pearl X (DAA) Balanced finalised template (base) |
| `extract_pdstmd.py` | `pdstmd_library.json` | the 11 finalised templates' PDS/TMD tables |
| `extract_pearl_returns.py` | `pearl_returns.json` | the Pearl Factsheets (5-yr return + Mgt fee) |
| `phase0_diff.py` | (analysis helper; imported by the above) | the 12 finalised templates |

The allocation spreadsheet, Portfolio Holdings workbook and `scenario_library.docx` are
copied straight from the Admin templates folder (no transform).

## When to re-run
- **New/updated finalised templates** → re-run `build_master.py` and `extract_pdstmd.py`.
- **New Pearl factsheets (quarterly)** → re-run `extract_pearl_returns.py`.
- Refresh the allocation / holdings spreadsheets by re-copying from the Admin templates.

Then commit the regenerated files and redeploy the skill (see `../DEPLOYMENT.md`).
