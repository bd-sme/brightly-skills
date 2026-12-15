# Deploying the master-SOA soatool to Brightly

How to make `run soatool on [client]` behave on Brightly (OpenClaw, Mac Mini) exactly as
it does in the dev box tests.

## What deploys (self-contained)
Everything the runtime needs is committed in the `soatool/` skill folder:

- `soatool.py` — the skill (discovery, pre-flight, generation).
- `Master_SOA_Template.docx` — the master template (bundled; used as the default when the
  config doesn't name one).
- Bundled data: `Asset Allocation Tables Risk Profile vs Recommended.xlsx`,
  `Portfolio Holdings.xlsx` (fallback only — the live `Portfolio Holdings <Mon> <Year>.xlsx` in
  Admin Templates/SOA Tables is read first), `pdstmd_library.json`, `pearl_returns.json`,
  `scenario_library.docx`.
- Helper modules: `build_risk_allocation.py`, `build_holdings.py`, `platform_library.py`,
  `fee_integration.py`, `strip_comments.py`.
- `requirements.txt`, `SKILL.md`, `HOW_TO.md`.

No hardcoded dev paths: the code loads bundled data relative to `__file__` and takes the
client folder as an argument, so it is portable to the Mac.

## Prerequisites on Brightly (Mac)
1. **Both skills present** — `soatool/` and `client-fee-comparison/` as sibling folders
   under `~/.openclaw/skills/` (soatool imports the fee engine via `../client-fee-comparison/scripts`).
2. **Python deps**: `pip3 install -r ~/.openclaw/skills/soatool/requirements.txt`
   (`pywin32` is marked Windows-only and is skipped on macOS).
3. **LibreOffice** — required to read OMNILife `.doc` quotes on macOS:
   `brew install --cask libreoffice` (provides `soffice`). This is the Mac equivalent of the
   dev box's MS Word path; the conversion chain is soffice → (Windows: MS Word) → macOS textutil.

## Path mapping (dev ↔ Brightly)
The agent passes the client folder; only the base path differs:

| Library | Windows dev | Brightly (Mac) |
|---|---|---|
| Client Folders | `C:\Users\<you>\brightday\Brightday Australia - Documents\Client Folders\…` | `/Users/<ops-host>/Library/CloudStorage/OneDrive-brightday/Brightday Australia - Client Folders/…` |
| Admin templates | `…\Admin ( Do Not Touch )\Templates\…` | `…/Brightday Australia - Admin ( Do Not Touch )/…` |

The master template and data are bundled, so no template path needs mapping.

## Go-live steps
1. Merge `feature/master-soa-template` → `release-develop` → human review → `master`
   (the repo's normal flow; no CI auto-deploy).
2. **On the Brightly Mac Mini** (manual):
   ```bash
   cp -r soatool/               ~/.openclaw/skills/
   cp -r client-fee-comparison/ ~/.openclaw/skills/
   pip3 install -r ~/.openclaw/skills/soatool/requirements.txt
   # ensure LibreOffice is installed (brew install --cask libreoffice)
   openclaw gateway restart      # or /new in the session
   ```

## How it runs on Brightly (identical to the dev tests)
1. Paraplanner: **"run soatool on [client]"**.
2. Agent runs the pre-flight: `python3 soatool.py --preflight "<client folder>"` → shows
   resolved values, decisions, data issues, `ready_to_generate`.
3. Paraplanner clears data issues and answers decisions; agent reads any super
   statement / screenshot for current holdings and assembles the fee scenario.
4. Agent generates with a config of just `client_folder` + `scenario` (+ `model`/`fee_scenario`/
   `current_option` as needed) — the bundled master is the default template. Output → the
   client's `Brightly/` folder.
5. Agent runs `soa-compliance-check` (qacheck) over the draft.

## Parity notes (dev vs Brightly)
- **.doc quotes**: dev uses MS Word (COM); Brightly uses LibreOffice — same result (tables
  preserved). Both fall through cleanly if the converter is absent (quote fields stay red).
- **Everything else** (discovery, KYC/FF reading, allocation/holdings/performance/fee tables,
  conditionals, renumbering, comment-strip) is pure Python + bundled data → byte-identical
  behaviour on both platforms.
- The bundled data (`pearl_returns.json`, `pdstmd_library.json`, allocation & holdings
  spreadsheets) are point-in-time snapshots — refresh via `tools/` when factsheets/templates
  update (see `tools/README.md`).

## Regenerating the bundled artifacts
The master template and the harvested data are produced by the scripts in `tools/`
(run on a machine with the source templates synced). See `tools/README.md`.
