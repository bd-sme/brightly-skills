#!/usr/bin/env python3
"""
Builds the synthetic Insurance Needs Calculator .xlsx + results .json by chaining
the REAL inscalc scripts:

    extract_ff_inputs.py (on the synthetic Fact Finder)
        -> ff_inputs.json
    a minimal BLANK calculator template (built here; populate_inscalc.py writes
       inputs by the coordinates in its FF_CELLS map, so the stub only needs the
       named sheet and empty cover tabs, not the full v3.6 layout)
        -> populate_inscalc.py
        -> populated .xlsx

Deliberately SKIPS the LibreOffice recalculation step — this is the point of the
fixture (case.DELIBERATE_GAPS["stale_workbook"]): inputs are written to the
'Fact Finder' sheet, but the Life/TPD/IP/Trauma tabs are never recalculated, so
their cached formula cells stay blank/zero. extract_results.py's own recalc_ok
check (Life Strategy-A income replacement / IP gross income, `s(life_rows, 3, 1) > 0
or s(ip_rows, 4, 1) > 0`) should correctly detect this and refuse to trust the
(nonexistent) cached values.
"""
import json
import os
import subprocess
import sys
from pathlib import Path

_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))

REPO_ROOT = Path(__file__).resolve().parents[3]
EXTRACT_FF_INPUTS = REPO_ROOT / "inscalc" / "scripts" / "extract_ff_inputs.py"
POPULATE = REPO_ROOT / "inscalc" / "scripts" / "populate_inscalc.py"


def build_blank_template(out_path):
    """A minimal blank calculator matching the real template's cell layout for the
    fields this fixture exercises. The Life/TPD/IP/Trauma tabs are intentionally
    near-empty — no formulas, no cached results — since a real blank template's
    formulas would need LibreOffice (or Excel) to evaluate, which this fixture
    deliberately never runs."""
    wb = Workbook()
    ffi = wb.active
    ffi.title = "Fact Finder"  # v3.6 sheet name (populate_inscalc.py matches on the "Fact Finder" substring)
    # Illustrative column-A labels only — they are NOT read by anything. populate_
    # inscalc.py writes every value by the (row, col) coordinates in its FF_CELLS
    # map (e.g. gross B10, mortgage B17, other debts B29), independent of these
    # labels; the stub just needs the named sheet to exist.
    labels = {
        2: "Current age", 3: "Retirement age", 4: "Annual gross income",
        5: "Annual AT income (calculated)", 6: "Partner gross income",
        7: "Partner AT income (calculated)", 8: "Years income to leave family",
        9: "Outstanding mortgage", 10: "Other debts",
        11: "Superannuation available to dependants", 12: "Liquid savings",
        13: "Child 1 age", 14: "Child 2 age", 15: "Child 3 age",
        16: "Child 4 age", 17: "Child 5 age",
        18: "Existing life cover (retained)", 19: "Existing TPD inside super (retained)",
        20: "Existing TPD outside super (retained)", 21: "Existing IP monthly (retained)",
        22: "Weeks sick leave accrued", 23: "Existing Trauma cover (retained)",
        24: "Spare income monthly", 28: "Manual life retention note",
        29: "IP benefit period", 30: "IP waiting period (manual)",
    }
    for row, label in labels.items():
        ffi.cell(row=row, column=1, value=label)

    # The four calculation tabs — present (so find_sheet() locates them) but with
    # no cached formula values, simulating a workbook that has never been
    # recalculated. A real blank template has formulas here; without a LibreOffice/
    # Excel recalc pass, openpyxl can't evaluate them anyway, so an intentionally
    # blank tab and a genuinely-never-recalculated real template look identical to
    # extract_results.py's recalc_ok check either way.
    for name in ("Life Insurance", "TPD Insurance", "Income Protection", "Trauma Insurance"):
        sh = wb.create_sheet(name)
        sh.cell(row=1, column=1, value=f"{name} — not recalculated (synthetic fixture)")

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def build(ff_xlsx_path, out_dir):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    ff_inputs_json = out_dir / "_ff_inputs.json"
    result = subprocess.run(
        [sys.executable, str(EXTRACT_FF_INPUTS), str(ff_xlsx_path), "Marcus_Whitfield",
         "--client-folder", str(out_dir)],
        check=True, capture_output=True, text=True, encoding="utf-8", env=_ENV,
    )
    # The script prints a confirmation line + warnings before the JSON block —
    # take from the first '{' onward.
    stdout = result.stdout
    start = stdout.find("{")
    json_text = stdout[start:] if start >= 0 else "{}"
    ff_inputs_json.write_text(json_text, encoding="utf-8")

    template_path = out_dir / "_blank_calculator_template.xlsx"
    build_blank_template(template_path)

    calc_out = out_dir / "Insurance Needs Calculator - Marcus Whitfield.xlsx"
    subprocess.run(
        [sys.executable, str(POPULATE),
         "--template", str(template_path),
         "--inputs", str(ff_inputs_json),
         "--output", str(calc_out)],
        check=True, env=_ENV,
    )
    return calc_out, ff_inputs_json


if __name__ == "__main__":
    ff_path = sys.argv[1] if len(sys.argv) > 1 else "tests/fixtures/synthetic/whitfield/Fact_Finder_Whitfield.xlsx"
    dest_dir = sys.argv[2] if len(sys.argv) > 2 else "tests/fixtures/synthetic/whitfield"
    calc, ffj = build(ff_path, dest_dir)
    print(f"Needs calculator written: {calc}")
    print(f"ff_inputs.json written: {ffj}")
