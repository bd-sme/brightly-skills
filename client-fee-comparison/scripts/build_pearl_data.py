#!/usr/bin/env python3
"""Regenerate data/dash_pearl_portfolios.json from the Pearl Fact Sheets.

Usage:
    python build_pearl_data.py "<path to Pearl Factsheets folder>"

Source (Brightday SharePoint / OneDrive):
    Brightday Australia - Documents / Admin ( Do Not Touch ) / Templates / Pearl Factsheets
    (URL: https://<tenant>.sharepoint.com/sites/<site> →
     Shared Documents/Admin ( Do Not Touch )/Templates/Pearl Factsheets)

For each Pearl model portfolio the factsheet gives the DASH managed-account
management fee ("Mgt Fee") and the underlying investment cost ("ICR"), plus the
current asset-class allocation. These feed the recommended side of a fee
comparison: name the portfolio in the scenario and calc_fees fills the ICR and
MDA management fee automatically.

Requires the `pdftotext` binary (poppler) on PATH.

This is the single source of truth for Pearl fee data — refresh it here when new
factsheets are published, commit, and redeploy. Do not read the factsheets ad hoc
at run time.
"""
import json
import re
import subprocess
import sys
from pathlib import Path

# DASH Investment Services (MDA operator) fees — constant across managed
# portfolios, disclosed on the DASH MDA schedule and in the SOA fee tables.
MDA_OPERATOR = {
    "name": "DASH Investment Services",
    "admin_fixed_pa": 120,
    "provider_pct": 0.0003,
    "source": "DASH Managed Account Service — Schedule 2 / SOA fee disclosure",
}

# Client-facing names used in SOAs map to the factsheet families:
#   Pearl Lite = Pearl X (SAA)   |   Pearl X = Pearl X (DAA)   |   Pearl Plus = Pearl Plus
CLIENT_FAMILY = {
    "Pearl X (SAA) ESG": "Pearl Lite ESG",
    "Pearl X (SAA)": "Pearl Lite",
    "Pearl X (DAA)": "Pearl X",
    "Pearl Plus": "Pearl Plus",
    "Pearl Lite (SAA)": "Pearl Lite",
    "Pearl Lite": "Pearl Lite",
}

ASSET_CLASSES = {
    "Alternative Assets": r"Alterna\s?(?:ti)?ve Assets\s+([\d.]+)\s*%",
    "Australian Shares": r"Australian Shares\s+([\d.]+)\s*%",
    "Cash": r"Cash\s+([\d.]+)\s*%",
    "Fixed Income": r"Fixed Income\s+([\d.]+)\s*%",
    "International Shares": r"Interna\s?(?:ti)?onal Shares\s+([\d.]+)\s*%",
    "Real Assets": r"Real Assets\s+([\d.]+)\s*%",
}


def pdftext(path):
    return subprocess.run(["pdftotext", "-layout", str(path), "-"],
                          capture_output=True, text=True, encoding="utf-8",
                          errors="replace").stdout


def parse_family_risk(stem):
    # stem like "Pearl Plus High Growth" or "Pearl X (DAA) High Conviction"
    m = re.match(r"(Pearl Plus|Pearl X \(DAA\)|Pearl X \(SAA\) ESG|Pearl X \(SAA\)|Pearl Lite \(SAA\)|Pearl Lite)\s+(.*)", stem)
    if m:
        return m.group(1), m.group(2).strip()
    return stem, ""


# Factsheets from 30 Nov 2026 use the client-facing names ("Pearl Lite Balanced",
# "Pearl X Balanced"); earlier ones used "Pearl X (SAA) Balanced" / "Pearl X (DAA) Balanced".
# Map the new names back to the factsheet families so portfolio keys, aliases and the
# DASH operator-fee flag stay the same whichever naming a factsheet uses.
_CANON = [
    (r"^Pearl Lite ESG\b", "Pearl X (SAA) ESG"),
    (r"^Pearl Lite(?! \(SAA\))\b", "Pearl X (SAA)"),
    (r"^Pearl X(?= (?!\())", "Pearl X (DAA)"),
]


def canonical(stem):
    for pat, rep in _CANON:
        new = re.sub(pat, rep, stem)
        if new != stem:
            return new
    return stem


def slug(name):
    return re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")


def build(fsdir, out_path):
    fsdir = Path(fsdir)
    pdfs = sorted(fsdir.glob("*.pdf"))
    if not pdfs:
        sys.exit(f"No PDFs found in {fsdir}")
    portfolios = {}
    as_at = None
    old = json.loads(Path(out_path).read_text(encoding="utf-8")) if Path(out_path).exists() else {}
    previous = old.get("portfolios", {})
    for pdf in pdfs:
        text = pdftext(pdf)
        # clean filename -> "Pearl X (DAA) High Conviction"
        stem = re.sub(r"^\[.*?\]\s*", "", pdf.stem)
        stem = re.sub(r"\s*-\s*Factsheet.*$", "", stem).strip()
        file_name = stem
        stem = canonical(stem)
        code = re.search(r"Model Code.{0,300}?\b(M\d{4})\b", text, re.S)  # code can sit on the next line
        mgt = re.search(r"Mgt Fee\s+([\d.]+)\s*%", text)
        icr = re.search(r"\bICR\s+([\d.]+)\s*%", text)
        gd = re.search(r"hold\s+(\d+)%\s+in growth assets\s+and.{0,400}?(\d+)%\s+in defensive", text, re.S)  # columns interleave
        aa_at = re.search(r"(\d{1,2} \w+ 20\d{2})", text)
        if aa_at and not as_at:
            as_at = aa_at.group(1)
        if not (mgt and icr):
            print(f"  ! skipped (no Mgt/ICR): {pdf.name}")
            continue
        family, risk = parse_family_risk(stem)
        client_family = CLIENT_FAMILY.get(family, family)
        client_name = f"{client_family} {risk}".strip()
        # Pearl X (DAA) and Pearl Plus carry the DASH MDA operator fees (admin +
        # provider). Pearl Lite = Pearl X (SAA) has the management fee only.
        operator_applies = ("(DAA)" in family) or (family == "Pearl Plus")
        alloc = {}
        for cls, pat in ASSET_CLASSES.items():
            m = re.search(pat, text)
            if m:
                alloc[cls] = float(m.group(1))
        mgt_pct = round(float(mgt.group(1)) / 100, 6)
        entry = {
            "name": stem,
            "client_name": client_name,
            "aliases": sorted({stem, client_name, file_name} | ({code.group(1)} if code else set())),
            "model_code": code.group(1) if code else None,
            "family": family,
            "client_family": client_family,
            "risk_profile": risk,
            "mda_operator_applies": operator_applies,
            "mda_management_pct": mgt_pct,
            "icr_pct": round(float(icr.group(1)) / 100, 6),
            "is_mda": mgt_pct > 0,
            "growth_pct": int(gd.group(1)) if gd else None,
            "defensive_pct": int(gd.group(2)) if gd else None,
            "asset_allocation": alloc,
        }
        # activity_fees come from ProductRex, not the factsheet: carry them over.
        if slug(stem) in previous and "activity_fees" in previous[slug(stem)]:
            entry["activity_fees"] = previous[slug(stem)]["activity_fees"]
        portfolios[slug(stem)] = entry

    data = {
        "_source": "Brightday Pearl Fact Sheets (SharePoint: Admin ( Do Not Touch )/Templates/Pearl Factsheets)",
        "_as_at": as_at or "unknown",
        "_note": ("Mgt Fee = DASH managed-account management fee (the SOA 'MDA Management Fee'); "
                  "ICR = underlying investment cost (the SOA 'Investment Fee'). MDA operator fees "
                  "(admin + provider) are constant and given in mda_operator. Refresh with "
                  "build_pearl_data.py when new factsheets are published."),
        "_naming": ("Client-facing names used in SOAs map to factsheet families: "
                    "Pearl Lite = Pearl X (SAA); Pearl X = Pearl X (DAA); Pearl Plus = Pearl Plus. "
                    "Each portfolio's `client_name`/`aliases` accept either name."),
        "mda_operator": MDA_OPERATOR,
        "portfolios": portfolios,
    }
    if "_activity_fees_note" in old:
        data["_activity_fees_note"] = old["_activity_fees_note"]
    Path(out_path).write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"Wrote {out_path} — {len(portfolios)} portfolios (as at {data['_as_at']})")


if __name__ == "__main__":
    default_src = str(Path.home() / "Library/CloudStorage/OneDrive-brightday"
                      / "Brightday Australia - Admin ( Do Not Touch )"
                      / "Templates/Pearl Factsheets")
    src = sys.argv[1] if len(sys.argv) > 1 else default_src
    out = Path(__file__).resolve().parent.parent / "data" / "dash_pearl_portfolios.json"
    build(src, out)
