# Pearl Performance Tables — mappings reference

This documents the fixed transformations the skill applies. Keep this file and
the constants at the top of `scripts/generate_pearl_tables.py` in sync.

## 1. Source

Everything for the Pearl product rows comes from the **`Perf Summary`** sheet of
the monthly workbook. Columns used:

| Col | Field       | Notes                                             |
|-----|-------------|---------------------------------------------------|
| B   | `Type`      | `Model`, `Instrument Group`, or `Instrument`      |
| C   | `TypeCode`  | e.g. `M0001`, `IG0016`, `XJOEBC.INDX`             |
| D   | `TypeName`  | internal name                                     |
| E–K | returns     | 1M, 3M, 1Y, 2Y, 3Y, 4Y, 5Y as **decimal fractions** (0.0098 = 0.98%). Missing = `-`. |

## 2. Model name mapping (internal → client-facing)

| Internal name pattern      | Client variant |
|----------------------------|----------------|
| `Pearl X (SAA) …` (no ESG) | **Pearl Lite** |
| `Pearl X (SAA) ESG …`      | **Pearl ESG**  |
| `Pearl X (DAA) …`          | **Pearl X**    |
| `Pearl Plus …`             | **Pearl Plus** |

The risk suffix (Conservative / Moderate / Balanced / Growth / High Growth /
High Conviction) is preserved. `High Conviction` models sit in the **High
Growth** risk block.

## 3. Model grouping & ordering

Grouped by risk profile in this order:
`Conservative → Moderate → Balanced → Growth → High Growth`.

Within each block, ordered by variant: `Pearl Lite → Pearl ESG → Pearl X →
Pearl Plus`, then by code (so High Growth precedes High Conviction).

## 4. Model benchmark rows (in the workbook)

Pulled automatically from the `.INDX` instruments in `Perf Summary`:

| Risk block   | Index code     | Displayed label                                        |
|--------------|----------------|--------------------------------------------------------|
| Conservative | `XJOEBC.INDX`  | S&P/ASX Blended Equity & Bond - Conservative Index     |
| Moderate     | `XJOEBB.INDX`  | S&P/ASX Blended Equity & Bond - Balanced Index (no Moderate index exists) |
| Balanced     | `XJOEBB.INDX`  | S&P/ASX Blended Equity & Bond - Balanced Index         |
| Growth       | `XJOEBG.INDX`  | S&P/ASX Blended Equity & Bond - Growth Index           |
| High Growth  | `XJOEBHG.INDX` | S&P/ASX Blended Equity & Bond - High Growth Index      |

## 5. Instrument-Group name mapping

Rule-based cleanup: `(SAA)` → `Lite`, `(DAA)` → dropped, `Focussed` → `Focused`,
collapse doubled spaces. Plus overrides:

| Code     | Client-facing name        |
|----------|---------------------------|
| `IG0017` | **Pearl Global Leaders** (internal: "Pearl International") |

## 6. Instrument-Group asset class & ordering

Grouped by asset class in this order:
`Cash → Fixed Income → Real Assets → Alternatives → Australian Shares →
International Shares`, then by code within each. Asset class per code:

| Asset class          | Codes                                     |
|----------------------|-------------------------------------------|
| Cash                 | IG0016                                    |
| Fixed Income         | IG0013, IG0014, IG0015                    |
| Real Assets          | IG0011                                    |
| Alternatives         | IG0012                                    |
| Australian Shares    | IG0001, IG0002, IG0003, IG0004, IG0005    |
| International Shares  | IG0006, IG0007, IG0008, IG0009, IG0010, IG0017 |

## 7. Instrument-Group benchmark rows (NOT in the workbook)

Read from `references/ig_benchmarks.csv` — one row per asset class, values in
percent units. Update monthly. Current labels:

| Asset class          | Benchmark label                                                        |
|----------------------|------------------------------------------------------------------------|
| Cash                 | 30 Day BBSW                                                            |
| Fixed Income         | Bloomberg Global Aggregate Float adjusted and Scaled Index Hedged into AUD |
| Real Assets          | S&P Real Assets Index                                                  |
| Alternatives         | Cash + 3% — **derived** from the Cash/BBSW row (+0.25/+0.75/+3.00 per period); leave its cells blank in the CSV |
| Australian Shares    | S&P/ASX 200                                                           |
| International Shares  | Solactive GBS Developed Markets (Ex Australia) Large & Mid Cap Index   |
