#!/usr/bin/env python3
"""
newsoatool: {{ModelPerformance}} is filled (regression, 2026-11-16).

The Pearl-names change (#50) removed the line that set `_pl`, but the performance block still
read it. The NameError was swallowed by a bare except, so every SOA since then left
{{ModelPerformance}} unresolved. Generates the synthetic Whitfield SOA (Pearl X, High Growth)
and checks the figure is the factsheet 5-year return less the Pearl X fee, and that the code
is not reported as unresolved in flags.json.

Run: python3 tests/test_soatool_model_performance.py
"""
import json
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "newsoatool"))
sys.path.insert(0, str(REPO_ROOT / "shared"))
import soatool  # noqa: E402

FIX = REPO_ROOT / "tests" / "fixtures" / "synthetic" / "whitfield"
TEMPLATE = REPO_ROOT / "newsoatool" / "Master_SOA_Template.docx"


def main():
    failures = []
    pr = json.loads((REPO_ROOT / "newsoatool" / "pearl_returns.json").read_text(encoding="utf-8"))
    for platform, model in (("Pearl X", "High Growth"), ("Pearl X", "High Conviction")):
        entry = pr[f"{platform}|{model}"]
        expected = f"{entry['return_5yr'] - entry['mgt_fee']:.2f}% p.a."
        with tempfile.TemporaryDirectory() as tmp:
            soatool._run_generate({
                "fact_finder": str(FIX / "Fact_Finder_Whitfield.xlsx"), "soa_template": str(TEMPLATE),
                "risk_profile": "High Growth", "model": model, "platform": platform,
                "scenario": "5", "no_insurance": True, "output_dir": tmp})
            flags = json.loads((Path(tmp) / "flags.json").read_text(encoding="utf-8"))
            if "{{ModelPerformance}}" in flags.get("unresolved_codes", []):
                failures.append(f"{platform} {model}: {{{{ModelPerformance}}}} unresolved")
            from docx import Document
            doc = Document(str(next(Path(tmp).glob("SOA_Draft_*.docx"))))
            text = "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
            text += "\n".join(p.text for p in doc.paragraphs)
            if expected not in text:
                failures.append(f"{platform} {model}: expected '{expected}' in the SOA")
    for f in failures:
        print("FAIL", f, file=sys.stderr)
    print("PASS: newsoatool ModelPerformance filled" if not failures else f"{len(failures)} failure(s)")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
