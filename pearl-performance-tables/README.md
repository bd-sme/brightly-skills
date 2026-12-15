# pearl-performance-tables

Monthly Brightday skill that rebuilds the two Pearl performance tables
(**Models** and **Instrument Groups**) from the raw "Model and Instrument Group
and Instrument Data" workbook, producing a styled Excel workbook and an HTML
preview.

## Quick start

```bash
pip3 install -r requirements.txt
python3 scripts/generate_pearl_tables.py "/path/to/MONTH.....xlsx" --month "August 2026"
```

Before running each month, update `references/ig_benchmarks.csv` with the six
Instrument-Group benchmark values for the month (the Model benchmark rows are
read automatically from the source workbook).

See `SKILL.md` for the full workflow and `references/mappings.md` for the
naming / grouping / benchmark mappings.
