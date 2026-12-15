---
name: pearl-performance-tables
description: Produces the monthly Pearl "Models" and "Instrument Groups" performance tables (Code / TypeName / Risk Profile or Asset Class / 1M-5Yr returns, with benchmark rows) from the monthly "Model and Instrument Group and Instrument Data" workbook, writing a styled Excel workbook and an HTML preview. Trigger phrase: "run pearl performance tables" (or "build the monthly Pearl tables").
metadata:
  openclaw:
    os: ["darwin"]
    requires:
      bins: ["python3"]
      pip: ["openpyxl"]
---

# Pearl Performance Tables (Brightday)

Rebuilds the two monthly Pearl performance tables from the raw data export:

- **Models** — the 21 Pearl model portfolios, grouped by risk profile, each risk
  block followed by its S&P/ASX Blended Equity & Bond index benchmark row.
- **Instrument Groups** — the 17 Pearl instrument groups, grouped by asset class,
  each block followed by its market-index benchmark row.

Output is a styled Excel workbook (two sheets) plus a matching HTML preview you
can screenshot straight into a report.

## What this skill is and is not

- It **reformats data that already exists** in the monthly workbook. It does not
  compute returns — the return figures come straight from the source file's
  `Perf Summary` sheet.
- It applies the fixed client-facing **name mapping** and **grouping/ordering**
  (see `references/mappings.md`) so the output matches the house layout.
- The Instrument-Group benchmark values are **not** in the source workbook, so
  they are read from an editable file you maintain — see Inputs.
- **No changelog entry.** Unlike the client-facing skills, this one has no client
  folder to log against — it's a firm-wide monthly artefact, not per-client. The
  shared `changelog.json` audit trail (`[ClientFolder]/Brightly/changelog.json`,
  written by kycnote/inscalc/soatool/newsoatool/client-fee-comparison/
  soa-compliance-check/super-insurance-tracker) doesn't apply here.

## Inputs

1. **The monthly source workbook** — the "Model and Instrument Group and
   Instrument Data" export (e.g. `AUGUST2026.V2.Model and Instrument Group and
   Instrument Data.xlsx`). Only its `Perf Summary` sheet is read.

2. **`references/ig_benchmarks.csv`** — the six Instrument-Group benchmark rows
   (BBSW, Bloomberg Global Aggregate, S&P Real Assets, Cash+3%, S&P/ASX 200,
   Solactive GBS). These are **not** in the source workbook, so update this file
   each month with the new values before running. Blank cells (e.g. 2 Yrs /
   4 Yrs for some indices) stay blank in the output. Values are in **percent**
   units (e.g. `4.05` means 4.05%). The Model benchmark rows are pulled
   automatically from the workbook and need no maintenance.

   The first column, **`period`**, stamps which month the benchmark values are
   for. Update it (e.g. `August 2026`) whenever you refresh the numbers. If it
   doesn't match the reporting month, the script does NOT carry the old figures
   forward: the Instrument-Group benchmark rows are output **blank** and
   flagged **"⚠ &lt;Month&gt; index data required"** (amber), and a loud warning
   prints to the console. Update the CSV values and the `period` column, then
   re-run to fill them in. (Blank 2 Yrs / 4 Yrs cells within an up-to-date row
   are intentional and are not flagged.)

   You only need to source **five** figures a month: BBSW, Bloomberg Global
   Aggregate, S&P Real Assets, S&P/ASX 200 and Solactive GBS. The sixth —
   **Cash + 3%** — is derived automatically from the 30 Day BBSW row (BBSW +3%
   p.a., pro-rated per period), so leave its value cells blank in the CSV.

## How to run

```bash
python3 scripts/generate_pearl_tables.py "/path/to/MONTH.Model and Instrument Group and Instrument Data.xlsx" --month "August 2026"
```

- `--month "August 2026"` sets the reporting-period label. If omitted, it is
  guessed from the filename.
- `--outdir DIR` sets where the two output files go (default: the source file's
  own folder).
- `--benchmarks PATH` overrides the benchmark CSV location (default:
  `references/ig_benchmarks.csv`).

Outputs (in `--outdir`):

```
Pearl_Performance_Tables_<Month>.xlsx
Pearl_Performance_Tables_<Month>.html
```

## Monthly checklist

1. Download the new monthly workbook.
2. Open `references/ig_benchmarks.csv` and paste in this month's six benchmark
   rows from the benchmark provider (leave 2 Yrs / 4 Yrs blank where the source
   has no value).
3. Run the command above with the correct `--month` label.
4. Open the `.html` to eyeball it, and the `.xlsx` for the report.

## When the product range changes

The name mapping, asset-class assignment and benchmark mapping are hardcoded to
the current Pearl range (`M0001`–`M0021`, `IG0001`–`IG0017`) and documented in
`references/mappings.md`. If a model/instrument group is added, renamed, or
recoded, update the mapping tables at the top of
`scripts/generate_pearl_tables.py` (and `mappings.md`) to match.

## Charts (generate_pearl_charts.py)

A companion script builds interactive "growth of $1,000,000" line charts from the
same workbook's monthly sheets:

- **Set A** — one chart per risk profile (variants Lite/ESG/X/Plus) plus a
  dedicated **High Conviction** chart; each has its matching S&P Blended
  benchmark as a dashed line (asterisked, footnoted).
- **Set B** — one chart per model type (Lite/ESG/X/Plus); lines are the risk
  profiles, including **High Conviction** as a tier above High Growth where it
  exists (Lite, X). No benchmark.

Interactive HTML: click a legend to toggle a line, 1/3/5 Yr + custom date-box
range (rebased to $1M at the start), per-chart Download PNG, gross-returns note
on every chart. Also writes an Excel workbook with static native line charts.

The page is **Pearl-themed** (cream/aubergine palette, taupe→mauve rules, Pearl
logo) using the bundled `references/pearl_logo.png`. Run:

```bash
python3 scripts/generate_pearl_charts.py "/path/to/MONTH...xlsx" --month "August 2026"
```

## Notes

- The July 2026 rebuild matched the existing tables exactly, with one correction:
  the Balanced-Index 3-Yr figure is **7.28%** (the true data value); the earlier
  hand-made table showed 8.61%, which was the Growth figure copied by mistake.
