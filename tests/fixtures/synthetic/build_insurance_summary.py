#!/usr/bin/env python3
"""
Builds the synthetic "insurance summary" reference document — the standalone
external insurer's cover summary a paraplanner has on file. Note: this is NOT the
same thing as an "OMNILife quote" (newsoatool/soatool's read_omnilife_quote() reads
a NEW recommended-insurer quote with a specific structured layout) — this case has
no new underwritten quote being obtained; the existing TAL policies just need a
review. The two policies' figures are already carried into the KYC note's
paraplanning/insurance narrative (see build_kyc_note.py) — this document is the
supporting reference file a paraplanner would file alongside it, built as a plain
docx so it exists in the fixture bundle for later workstreams to reference.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from case import CASE

from docx import Document
from docx.shared import Pt


def build(out_path):
    c = CASE["client"]
    ext = CASE["external_insurance"]
    full_name = f"{c['first_name']} {c['last_name']}"

    doc = Document()
    h = doc.add_heading(f"{ext['insurer']} — Existing Cover Summary", level=1)
    p = doc.add_paragraph(f"Client: {full_name}")
    p.add_run(f"\nInsurer: {ext['insurer']}").font.size = Pt(11)
    doc.add_paragraph("")

    for i, pol in enumerate(ext["policies"], 1):
        doc.add_heading(f"Policy {i} — {pol['policy_number']}", level=2)
        rows = [
            ("Type", pol["type"]),
            ("Life sum insured", f"${pol['life_sum_insured']:,}"),
            ("TPD sum insured", f"${pol['tpd_sum_insured']:,}"),
            ("Annual premium", f"${pol['annual_premium']:,.2f}"),
            ("Funding", pol["funding"]),
            ("Commenced", pol["commenced"]),
        ]
        table = doc.add_table(rows=0, cols=2)
        for label, value in rows:
            cells = table.add_row().cells
            cells[0].text = label
            cells[1].text = str(value)

    doc.add_paragraph("")
    doc.add_heading("Adviser note", level=2)
    doc.add_paragraph(ext["adviser_note"])

    total_life = sum(p["life_sum_insured"] for p in ext["policies"])
    total_tpd = sum(p["tpd_sum_insured"] for p in ext["policies"])
    doc.add_paragraph(
        f"Combined exposure across both policies: Life ${total_life:,} / "
        f"TPD ${total_tpd:,}."
    )

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path


if __name__ == "__main__":
    dest = sys.argv[1] if len(sys.argv) > 1 else \
        "tests/fixtures/synthetic/whitfield/TAL Existing Cover Summary - Marcus Whitfield.docx"
    p = build(dest)
    print(f"Insurance summary written: {p}")
